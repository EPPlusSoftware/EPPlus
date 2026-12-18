using EPPlus.Fonts.OpenType.Integration.DataHolders;
using EPPlus.Fonts.OpenType.TextShaping;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Interfaces.Fonts;
using OfficeOpenXml.Interfaces.RichText;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Integration.RichText
{
    /// <summary>
    /// A list of rich-text fragments with relation to eachother
    /// Essentially a paragraph handler
    /// </summary>
    public class LayoutSystem
    {
        /// <summary>
        /// The Unaltered input fragments
        /// </summary>
        public List<ITextFragmentBase> InputFragments { get; private set; }

        //The text of the entire paragraph
        //regardless of linebreaking or style runs
        string FullText;
        private List<CharInfo> AllChars { get; set; }= new List<CharInfo>();
        List<int> SeparatorIndicies = new List<int>();
        List<int> ParagraphSeparatorIndicies = new List<int>();
        List<Paragraph> SubParagraphs = new List<Paragraph>();
        private List<StyleRun> StyleRuns { get; set; } = new List<StyleRun>();
        int FullTextLength = 0;
        int FullTextLastIdx = 0;


        TextLineCollection WrappedLineCollection;
        private readonly OpenTypeFontEngine _engine;

        // How the fonts of the fragments are resolved, see FontResolutionMode.
        private readonly FontResolutionMode _resolutionMode;

        public LayoutSystem(OpenTypeFontEngine engine, List<TextFragment> preFragments)
            : this(engine, preFragments.Cast<ITextFragmentBase>().ToList())
        {
        }

        public LayoutSystem(OpenTypeFontEngine engine, IEnumerable<IRichTextFormatEssential> preFragments)
            : this(engine, preFragments, FontResolutionMode.Default)
        {
        }

        /// <summary>
        /// Creates a layout system that resolves the fonts of the fragments for the given output
        /// kind, see <see cref="FontResolutionMode"/>.
        /// </summary>
        public LayoutSystem(OpenTypeFontEngine engine, IEnumerable<IRichTextFormatEssential> preFragments, FontResolutionMode resolutionMode)
        {
            if (engine == null)
                throw new ArgumentNullException("engine");
            _engine = engine;
            _resolutionMode = resolutionMode;

            InputFragments = new List<ITextFragmentBase>();
            foreach (var preFrag in preFragments)
            {
                var frag = new TextFragmentBase(preFrag);
                InputFragments.Add(frag);
            }
            InitializeLayout();
        }

        public LayoutSystem(OpenTypeFontEngine engine, IEnumerable<ITextFragmentBase> fragments)
            : this(engine, fragments, FontResolutionMode.Default)
        {
        }

        /// <summary>
        /// Creates a layout system that resolves the fonts of the fragments for the given output
        /// kind, see <see cref="FontResolutionMode"/>.
        /// </summary>
        public LayoutSystem(OpenTypeFontEngine engine, IEnumerable<ITextFragmentBase> fragments, FontResolutionMode resolutionMode)
        {
            if (engine == null)
                throw new ArgumentNullException("engine");
            _engine = engine;
            _resolutionMode = resolutionMode;

            InputFragments = fragments.ToList();
            InitializeLayout();
        }

        private void InitializeLayout()
        {
            if (InputFragments != null && InputFragments.Count > 0)
            {
                //Extract basic info about the entire paragraph
                InitalizeAllTextAndCharInfo();
                //Split into sub paragraphs
                Segmentation();

                //TODO: Bi-directional analysis (level-runs) these will need to be merged with style runs

                //Segmenting Style Runs (Itimization)
                Itemization();

                //Apply shaping (Scripting and Cluster) in simplest of terms Measure widths/heights of characters in runs
                Shaping();
            }
            //Line-breaking (Is called by user instead)
            //Wrap();
        }

        /// <summary>
        ///  Extract basic info about the entire paragraph
        /// </summary>
        void InitalizeAllTextAndCharInfo()
        {
            List<int> fragmentStartIdx = new List<int>();
            int allCharIdx = 0;
            int fragmentIdx = 0;
            foreach (var fragment in InputFragments)
            {
                int spanIndex = 0;
                foreach (var c in fragment.Text)
                {
                    var currCharInfo = new CharInfo(allCharIdx, fragmentIdx, spanIndex);
                    AllChars.Add(currCharInfo);
                    if (char.IsSeparator(c))
                    {
                        currCharInfo.IsSeparator = true;
                        SeparatorIndicies.Add(allCharIdx);
                    }
                    else if(c == '\n' || c == '\r')
                    {
                        currCharInfo.IsSeparator = true;
                        SeparatorIndicies.Add(allCharIdx);
                    }

                    spanIndex++;
                    allCharIdx++;
                }
                FullText += fragment.Text;
                fragmentIdx++;
            }
            FullTextLength = allCharIdx;
            FullTextLastIdx = FullTextLength - 1;
            if(FullTextLength != 0 && FullTextLastIdx == 0)
            {
                FullTextLastIdx = 1;
            }
        }

        //Split paragraphs along paragraph separators
        void Segmentation()
        {
            int lastParagraphIdx = 0;
            UnicodeCategory category = UnicodeCategory.ParagraphSeparator;

            for (int i = 0; i < SeparatorIndicies.Count; i++)
            {
                var sepIdx = SeparatorIndicies[i];
                if (CharUnicodeInfo.GetUnicodeCategory(FullText[sepIdx]) == category)
                {
                    ParagraphSeparatorIndicies.Add(sepIdx);
                    var section = new Paragraph(lastParagraphIdx, sepIdx - 1, GetFullText, GetSection);
                    SubParagraphs.Add(section);
                    lastParagraphIdx = sepIdx;
                }
                else if (CharUnicodeInfo.GetUnicodeCategory(FullText[sepIdx]) == UnicodeCategory.LineSeparator || FullText[sepIdx] == '\r' || FullText[sepIdx] == '\n')
                {
                    if (sepIdx < FullTextLastIdx && FullText[sepIdx] == '\r' && FullText[sepIdx + 1] == '\n')
                    {
                        //windows
                        if (SeparatorIndicies[i+1] == sepIdx + 1)
                        {
                            i++;
                        }

                    }

                    //Mac, Linux or end of FullText. In all cases there is only one char to handle
                    ParagraphSeparatorIndicies.Add(sepIdx);
                    var section = new Paragraph(lastParagraphIdx, sepIdx - 1, GetFullText, GetSection);
                    SubParagraphs.Add(section);
                    lastParagraphIdx = sepIdx;
                }
            }

            var lastSection = new Paragraph(lastParagraphIdx, FullTextLength-1, GetFullText, GetSection);
            SubParagraphs.Add(lastSection);
        }

        /// <summary>
        /// Seperating input into style-runs
        /// </summary>
        void  Itemization()
        {
            var subParagraphStartIdx = SubParagraphs[0].FullTextStart;
            var currIdx = subParagraphStartIdx;
            var currFragIdx = 0;
            if (AllChars != null && AllChars.Count != 0)
            {
                currFragIdx = AllChars[0].Fragment;

                var lastRunIdx = 0;

                for (int i = 0; i < SubParagraphs.Count; i++)
                {
                    subParagraphStartIdx = SubParagraphs[i].FullTextStart;
                    currIdx = subParagraphStartIdx;

                    currFragIdx = AllChars[currIdx].Fragment;

                    for (int j = 0; j < SubParagraphs[i].Length; j++)
                    {
                        currIdx = subParagraphStartIdx + j;
                        if (AllChars[currIdx].Fragment != currFragIdx)
                        {
                            //We have moved one beyond the last char to apply the given style.
                            //Therefore -1 (unless it is on the very first idx)
                            var styleRun = new StyleRun(currFragIdx, lastRunIdx, currIdx -1, GetFullText, GetSection);
                            StyleRuns.Add(styleRun);
                            //TODO: Technically this should not get its own list it should refer back here
                            SubParagraphs[i].AddStyleRun(styleRun);
                            currFragIdx = AllChars[currIdx].Fragment;
                            lastRunIdx = currIdx;
                        }
                    }

                }

                var LastRun = new StyleRun(currFragIdx, lastRunIdx, currIdx, GetFullText, GetSection);
                StyleRuns.Add(LastRun);
                SubParagraphs[SubParagraphs.Count - 1].AddStyleRun(LastRun);
            }

            //if(AllChars.Count == 0)
            //{
            //    //Handle empty run
            //    var LastRun = new StyleRun(currFragIdx, 0, currIdx, GetFullText, GetSection);
            //    StyleRuns.Add(LastRun);
            //    SubParagraphs[SubParagraphs.Count - 1].AddStyleRun(LastRun);
            //}
        }

        /// <summary>
        /// Shaping (calculating widths, heights etc.)
        /// </summary>
        /// <param name="fontDirectories"></param>
        /// <param name="shapeLight">Set to false for slower more exact positioning (very rarely neccesary)</param>
        void Shaping(bool shapeLight = true)
        {
            if (InputFragments != null && InputFragments.Count > 0)
            {
                if (StyleRuns != null && StyleRuns.Count > 0)
                {

                    foreach (var styleRun in StyleRuns)
                    {
                        var inputFrag = InputFragments[styleRun.FragmentIndex];
                        var shaper = _engine.GetMeasurementShaper(inputFrag.RichTextOptions.Family, inputFrag.RichTextOptions.SubFamily, _resolutionMode);

                        if (shapeLight)
                        {
                            double spaceWidth;
                            var charWidths = MeasureCharWidths(styleRun, inputFrag, shaper, out spaceWidth);

                            inputFrag.AscentPoints = shaper.GetAscentInPoints(inputFrag.RichTextOptions.Size);
                            inputFrag.DescentPoints = shaper.GetDescentInPoints(inputFrag.RichTextOptions.Size);

                            int charIdx = styleRun.FullTextStart;
                            foreach (var width in charWidths)
                            {
                                if (charIdx < AllChars.Count)
                                {
                                    AllChars[charIdx].Width = width;
                                    charIdx++;
                                }
                            }

                            styleRun.SetCharWidths(charWidths, spaceWidth);
                        }
                        else
                        {
                            throw new NotImplementedException("Proper shaping has not been implemented here yet");
                        }
                    }

                    var lastFragment = InputFragments[InputFragments.Count - 1];
                    var lastRun = StyleRuns[StyleRuns.Count - 1];
                    var lastShaper = _engine.GetMeasurementShaper(lastFragment.RichTextOptions.Family, lastFragment.RichTextOptions.SubFamily, _resolutionMode);
                    double LastspaceWidth;
                    var lastCharWidths = MeasureCharWidths(lastRun, lastFragment, lastShaper, out LastspaceWidth);

                    lastRun.SetCharWidths(lastCharWidths, LastspaceWidth);
                }
            }
        }

        /// <summary>
        /// The width of each character of a style run in points, and the width of a space.
        /// When the fragment has character spacing or small caps (<see cref="ITextCharacterLayout"/>),
        /// they are included: lowercase letters in small caps are measured as capitals at
        /// <see cref="TextCharacterLayout.SmallCapsScale"/> of the size, and the spacing is added to every
        /// character that gets it, see <see cref="TextCharacterLayout.IsSpacedCharacter"/>.
        /// </summary>
        private static double[] MeasureCharWidths(StyleRun styleRun, ITextFragmentBase fragment, ITextShaper shaper, out double spaceWidth)
        {
            var size = (float)fragment.RichTextOptions.Size;
            var layout = fragment.RichTextOptions as ITextCharacterLayout;
            var smallCaps = layout != null && layout.SmallCaps;
            var spacing = layout != null ? layout.Spacing : 0D;

            var text = styleRun.Text;
            // Simple case mapping keeps the length, so the widths stay aligned with the text.
            var measuredText = smallCaps && text != null ? text.ToUpperInvariant() : text;

            double[] charWidths = new double[styleRun.Length + 1];
            shaper.ShapeLight(measuredText).FillCharWidths(size, charWidths, styleRun.Length + 1);
            spaceWidth = shaper.Shape(" ").GetWidthInPoints(size) + spacing;

            if ((smallCaps || spacing != 0D) && text != null)
            {
                var n = Math.Min(text.Length, charWidths.Length);
                for (int i = 0; i < n; i++)
                {
                    if (smallCaps && TextCharacterLayout.IsSmallCapsLetter(text[i]))
                    {
                        charWidths[i] *= TextCharacterLayout.SmallCapsScale;
                    }
                    if (spacing != 0D && TextCharacterLayout.IsSpacedCharacter(text, i))
                    {
                        charWidths[i] += spacing;
                    }
                }
            }
            return charWidths;
        }

        public List<char> AdditionalWrappingChars = new List<char>();

        /// <summary>
        /// Wrapping/line breaking
        /// </summary>
        /// <param name="fontDirectories"></param>
        /// <param name="maxWidth"></param>
        /// <returns></returns>
        public TextLineCollection Wrap(double maxWidth)
        {
            if (InputFragments == null || InputFragments.Count <= 0)
            {
                return new TextLineCollection();
            }
            var inputRt = InputFragments[0];
            var shaper = _engine.GetMeasurementShaper(inputRt.RichTextOptions.Family, inputRt.RichTextOptions.SubFamily, _resolutionMode);
            var layoutEngine = new TextLayoutEngine(_engine, shaper, _resolutionMode);
            var wrappedLines = layoutEngine.WrapRichTextRuns(StyleRuns, maxWidth, AdditionalWrappingChars);

            if(wrappedLines.Count > 1)
            {
                //This could be done during wrapping technically for optimization
                for (int i = 1; i < wrappedLines.Count-1; i++)
                {
                    var startIdx = wrappedLines[i].InternalLineFragments[0].StartOriginal;
                    var len = wrappedLines[i].Text?.Length??0;
                    for(int j = startIdx; j< (startIdx + len); j++)
                    {
                        AllChars[j].Line = i;
                    }

                    //if (wrappedLines[i].Text == null)
                    //{
                    //    wrappedLines[i].lines
                    //}
                }
            }

            WrappedLineCollection = new TextLineCollection(wrappedLines, InputFragments, true);
            return WrappedLineCollection;
        }

        /// <summary>
        /// Lays out the text stacked: one character (grapheme cluster) per line, each upright.
        /// Used for stacked vertical text (vert="wordArtVert" etc.). Line breaks in the text are skipped.
        /// </summary>
        /// <returns>One line per character</returns>
        public TextLineCollection WrapStacked()
        {
            if (InputFragments == null || InputFragments.Count <= 0)
            {
                return new TextLineCollection();
            }
            var inputRt = InputFragments[0];
            var shaper = _engine.GetMeasurementShaper(inputRt.RichTextOptions.Family, inputRt.RichTextOptions.SubFamily, _resolutionMode);
            var layoutEngine = new TextLayoutEngine(_engine, shaper, _resolutionMode);
            WrappedLineCollection = layoutEngine.BuildVerticalLineCollection(InputFragments);
            return WrappedLineCollection;
        }

        /// <summary>
        /// This returns the first letter with input 0,0
        /// The first two with 0,1 etc.
        /// </summary>
        /// <param name="startIdx"></param>
        /// <param name="endIdx"></param>
        /// <returns></returns>
        /// <exception cref="InvalidOperationException"></exception>
        private string GetSection(int startIdx, int endIdx)
        {
            //if(startIdx == 0 && endIdx == 0)
            //{
            //    return "";
            //}

            if(startIdx > FullTextLastIdx)
            {
                throw new InvalidOperationException($"Cannot GetSection. StartIdx: '{startIdx}' is larger than LastIdx: '{FullTextLastIdx}' ");
            }
            if(endIdx > FullTextLastIdx)
            {
                throw new InvalidOperationException($"Cannot GetSection. EndIdx: '{endIdx}' is larger than LastIdx: '{FullTextLastIdx}'");
            }
            var len = endIdx - startIdx + 1;
            len = len + startIdx > (FullText.Length-1) ? FullTextLength - startIdx : len;
            var subString = FullText.Substring(startIdx, len);
            return subString;
        }

        string GetFullText()
        {
            return FullText;
        }

        public List<string> GetTextOfAllTextRuns()
        {
            List<string> runs = new List<string>();
            foreach (var run in StyleRuns)
            {
                runs.Add(run.Text);
            }
            return runs;
        }

        public int GetParagraphSeparatorCount()
        {
            return ParagraphSeparatorIndicies.Count;
        }

        List<CharInfo> GetCharInfoOfStyleRun(StyleRun run)
        {
            List<CharInfo> infoLst = new List<CharInfo>();
            for (int i = 0; i < run.Length; i++)
            {
                var charIdx = run.FullTextStart + i;
                infoLst.Add(AllChars[charIdx]);
            }
            return infoLst;
        }

        //Get paragraphindex

    }
}
