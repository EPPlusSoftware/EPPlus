using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.DrawingRenderer.RenderItems.Textbox;
using EPPlus.Fonts.OpenType;
using EPPlus.Fonts.OpenType.Integration;
using EPPlus.Fonts.OpenType.Integration.DataHolders;
using EPPlus.Fonts.OpenType.Integration.RichText;
using EPPlus.Fonts.OpenType.TextShaping;
using EPPlus.Graphics;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Interfaces.RichText;

namespace EPPlus.Export.ImageRenderer.RenderItems.Shared
{
    /// <summary>
    /// Text alignment
    /// </summary>
    public enum TextAlignment
    {
        /// <summary>
        /// Left alignment
        /// </summary>
        Left,
        /// <summary>
        /// Center alignment
        /// </summary>
        Center,
        /// <summary>
        /// Right alignment
        /// </summary>
        Right,
        /// <summary>
        /// Distributes the text words across an entire text line
        /// </summary>
        Distributed,
        /// <summary>
        /// Align text so that it is justified across the whole line.
        /// </summary>
        Justified,
        /// <summary>
        /// Aligns the text with an adjusted kashida length for Arabic text
        /// </summary>
        JustifiedLow,
        /// <summary>
        /// Distributes Thai text specially, specially, because each character is treated as a word
        /// </summary>
        ThaiDistributed
    }

    public enum TextLineSpacing
    {
        /// <summary>
        /// Single line spacing
        /// </summary>
        Single,
        /// <summary>
        /// 1.5 lines
        /// </summary>
        OneAndAHalf,
        /// <summary>
        /// Double line spacing
        /// </summary>
        Double,
        /// <summary>
        /// Exact point spacing
        /// </summary>
        Exactly,
        /// <summary>
        /// Multiple line spacing
        /// </summary>
        Multiple
    }

    public abstract class ParagraphRenderItem : RenderItem
    {
        /// <summary>
        /// The family of the default font of a paragraph that has no font of its own: the default
        /// font of a new workbook.
        /// </summary>
        public const string FallbackFontFamily = "Aptos Narrow";
        /// <summary>
        /// The size in points of the default font of a paragraph that has no font of its own.
        /// </summary>
        public const float FallbackFontSize = 11;
        protected double LeftMargin { get; set; }
        protected double RightMargin { get; set; }        
        protected double LineSpacingAscendantOnly { get; set; }
        protected bool IsFirstParagraph { get; set; }

        protected LayoutSystem _layoutSystem;

        protected RichTextCollectionBase _textFragments = new RichTextCollectionBase();

        public double ParagraphLineSpacing { get; protected set; }

        RichTextFormatBase? _paragraphRichText = null;

        internal protected RichTextFormatBase? ParagraphRichText
        {
            get
            {
                return _paragraphRichText;
            }
            set
            {
                _paragraphRichText = value;
            }
        }

        protected TextAlignment _alignment;

        //After setting alignment we must re-calculate the rows
        public TextAlignment HorizontalAlignment 
        { get 
            { 
                return _alignment; 
            } 
            set 
            { 
                _alignment = value;
                var origRuns = Runs;
                WrapTextFragmentsAndGenerateTextRuns();
                if (Runs.Count != 0)
                {
                    ImportStyles();
                }
            } 
        }
        public List<TextRunRenderItem> Runs { get; set; } = new List<TextRunRenderItem>();
        public TextLineCollection Lines { get; protected set; }
        public bool DisplayBounds { get; set; } = false;

        public override RenderItemType Type => RenderItemType.Paragraph;

        public bool AutoSize = false;

        private FontFormatBase _defaultParagraphFont;

        /// <summary>
        /// The default font of the paragraph. The family is substituted for the render target on assignment.
        /// </summary>
        public FontFormatBase DefaultParagraphFont
        {
            get { return _defaultParagraphFont; }
            set
            {
                _defaultParagraphFont = value;
                ApplyFontTarget(value);
            }
        }

        protected double ParentMaxWidth;
        protected double ParentMaxHeight;



        protected RenderTextBody ParentTextBody { get; set; }

        protected double? _lsMultiplier = null;

        protected bool TextIfEmptyIsNull { get; set; }

        protected bool LinespacingIsExact
        {
            get
            {
                return _lsMultiplier.HasValue == false;
            }
        }

        protected RenderContext RenderContext { get; private set; }



        protected TextLineSpacing _lsType;
        protected double? _centerAdjustment;

        protected ParagraphRenderItem(RenderContext renderContext, BoundingBox parent, bool setFallbackDefaultFont = true) : base(parent)
        {
            RenderContext = renderContext;
            Name = "Paragraph";
            if (setFallbackDefaultFont)
            {
                var defaultFont = new MeasurementFont { FontFamily = FallbackFontFamily, Size = FallbackFontSize, Style = MeasurementFontStyles.Regular };
                DefaultParagraphFont = new FontFormatBase(defaultFont);
            }
        }

        protected ParagraphRenderItem(RenderContext renderContext, BoundingBox parent, RenderTextBody textBody, bool setFallbackDefaultFont = true)
            : this(renderContext, parent, setFallbackDefaultFont)
        {
            InitBasedOnParent(textBody);
            Name = "Paragraph";
        }

        protected ParagraphRenderItem(RenderContext renderContext, BoundingBox parent, RenderTextBody textBody, string text, bool setFallbackDefaultFont = true)
            : this(renderContext, parent, textBody, setFallbackDefaultFont)
        {
            _lsMultiplier = 1d;
            ImportLinesAndTextRunsBase(text);
        }

        protected ParagraphRenderItem(RenderContext renderContext, BoundingBox parent, RenderTextBody textBody, IRichTextFormatSimple rtFormat)
            : this(renderContext, parent, textBody, false)
        {
            _lsMultiplier = 1d;
            DefaultParagraphFont = new FontFormatBase(rtFormat.Family, rtFormat.SubFamily, rtFormat.Size);
            AddRichText(rtFormat);
        }

        protected ParagraphRenderItem(RenderContext renderContext, BoundingBox parent, RenderTextBody textBody, IRichTextFormatDrawing rtFormat)
            : this(renderContext, parent, textBody, false)
        {
            AddRichText(rtFormat);
        }

        protected double GetAlignmentHorizontal(TextAlignment txAlignment)
        {
            double x = 0;
            switch (txAlignment)
            {
                case TextAlignment.Left:
                default:
                    x = Left + LeftMargin;
                    break;
                case TextAlignment.Center:
                    x = (Right / 2) + LeftMargin - RightMargin;
                    break;
                case TextAlignment.Right:
                    x = Right - RightMargin;
                    break;
            }

            return x;
        }


        void InitBasedOnParent(RenderTextBody textBody)
        {
            ParentTextBody = textBody;
            ParentMaxWidth = textBody.MaxWidth;
            ParentMaxHeight = textBody.MaxHeight;
            AutoSize = textBody.AutoSize;

            if (AutoSize == false)
            {
                Width = textBody.Width;
                Height = textBody.Height;
            }
            else
            {
                //Set to max until measured
                Width = ParentMaxWidth;
                Height = ParentMaxHeight;
            }
        }

        TextLineCollection WrapFragmentsToLines(List<ITextFragmentBase>? fragments = null)
        {
            //if (TextIfEmptyIsNull && (_textFragments == null || _textFragments.Count <= 0))
            //{
            //    if(_textFragments == null)
            //    {
            //        _textFragments = new RichTextCollectionBase();
            //    }
            //    _textFragments.Add(new RichTextFormatSimple("", DefaultParagraphFont.Family, DefaultParagraphFont.Size));
            //}

            //This is highly innefficent. Really, LayoutSystem should be 
            //Holding the fragments from the start/wrapping should only be done when textFragments are fully complete
            _layoutSystem = new LayoutSystem(RenderContext.FontEngine, _textFragments, RenderContext.ResolutionMode);
            _layoutSystem.AdditionalWrappingChars = _additionalWrappingChars;

            if (ParentTextBody != null && ParentTextBody.Stacked)
            {
                //Stacked text has one character per line, the width does not matter.
                return _layoutSystem.WrapStacked();
            }

            //if (fragments == null && _layoutSystem == null)
            //{
            //    _layoutSystem = new LayoutSystem(_textFragments);
            //}

            double maxWidthInPoints;
            if(AutoSize)
            {
                if(ParentTextBody != null)
                {
                    ParentMaxWidth = ParentTextBody.MaxWidth;
                }
                maxWidthInPoints = Math.Round(ParentMaxWidth - RightMargin - LeftMargin, 0, MidpointRounding.AwayFromZero);
            }
            else
            {
                maxWidthInPoints = Width;
            }
            return _layoutSystem.Wrap(maxWidthInPoints);
        }

        /// <summary>
        /// Substitutes the font family for the render target. Every font that reaches measurement must pass
        /// through here, since text runs output the same font object they were measured with.
        /// </summary>
        protected void ApplyFontTarget(IFontFormatBase font)
        {
            if (font == null || RenderContext == null)
                return;
            font.Family = RenderContext.GetFamilyForTarget(font.Family);
        }

        private void AddRichTextBase(IRichTextFormatSimple rt)
        {
            if (_textFragments == null)
            {
                _textFragments = new RichTextCollectionBase();
            }

            if (string.IsNullOrEmpty(rt.Text) == false)
            {
                ApplyFontTarget(rt);
                _textFragments.Add(rt);
            }
        }


        protected void AddDefaultTextFragment(string text, RichTextFormatSimple inputDefault = null)
        {
            RichTextFormatSimple defaults;
            if (inputDefault == null)
            {
                defaults = new RichTextFormatSimple();
            }
            else
            {
                defaults = inputDefault;
            }
            defaults.Text = text;
            defaults.SetFont(DefaultParagraphFont);

            AddRichTextBase(defaults);
        }

        protected void ImportLinesAndTextRunsBase(string textIfEmpty, RichTextFormatSimple defaults = null)
        {
            if(string.IsNullOrEmpty(textIfEmpty))
            {
                TextIfEmptyIsNull = true;
            }
            else
            {
                TextIfEmptyIsNull = false;
            }

            AddDefaultTextFragment(textIfEmpty, defaults);
            WrapTextFragmentsAndGenerateTextRuns();
        }

        public double GetSpaceMargin()
        {
            double spaceMargin = 0;
            if(Lines != null && Lines.SpaceWidthsPerLine != null && Lines.Count > 0)
            {
                spaceMargin = Lines.SpaceWidthsPerLine[Lines.idxOfLargestLine];
            }
            return spaceMargin;
        }

        protected void WrapTextFragmentsAndGenerateTextRuns()
        {
            Lines = WrapFragmentsToLines();
            Runs.Clear();

            //In points
            double widthOfLargestLine = 0;
            //Set to 0 then grow to size of content after wrap/measure
            //This as an empty paragraph should have no real size
            double combinedHeight = 0;

            //has value if there is linespacing otherwise isNaN
            //Don't do this on the actual property as a paragraph can have a fallback linespacing without it being applied
            //(e.g. paragraph linespacing is set in the ooxml but the paragraph contains no textruns)
            //We should not change the 'ParagraphLineSpacing' variable directly here
            double lineSpacingResult = LinespacingIsExact ? ParagraphLineSpacing : double.NaN;

            if (Lines != null && Lines.Count != 0)
            {
                widthOfLargestLine = Lines.LargestWidthWithoutSpace;
                combinedHeight = Lines.GetHeightOfCollection(_lsMultiplier, lineSpacingResult);

                Width = widthOfLargestLine + RightMargin;
                //SetHorizontalAlignment(widthOfLargestLine);

                int lineIdx = 0;
                foreach (var line in Lines)
                {
                    double lineDist = widthOfLargestLine - line.GetWidthWithoutTrailingSpaces();
                    double prevWidth = CalculatePrevWidthBasedOnAlignment(lineDist);

                    foreach (var lineFragment in line.LineFragments)
                    {
                        var displayText = lineFragment.Text;

                        int rtIdx = -1;
                        if (_layoutSystem != null && lineFragment.OriginalTextFragment != null && _layoutSystem.InputFragments.Count > 0)
                        {
                            rtIdx = _layoutSystem.InputFragments.IndexOf(lineFragment.OriginalTextFragment);
                        }

                        var run = CreateTextRun(this, displayText, rtIdx);
                        // Spacing and small caps come from the fragment the text was measured with.
                        // Stacked text has one character per line, where layout does not apply them.
                        if (rtIdx >= 0 && (ParentTextBody == null || ParentTextBody.Stacked == false))
                        {
                            run.ImportCharacterLayout(_layoutSystem.InputFragments[rtIdx].RichTextOptions as ITextCharacterLayout);
                        }
                        //Potentially we could import styling here instead but that leads to multiple issues.
                        //We may need to move it back here for auto-size reasons
                        if (string.IsNullOrEmpty(displayText))
                        {
                            run.Left = 0;
                        }
                        else
                        {
                            run.Left = prevWidth;
                        }

                        run.YPosition = Lines.GetBaseLinePosition(lineIdx, lineSpacingResult);
                        run.Width = lineFragment.Width;
                        prevWidth += lineFragment.Width;

                        Runs.Add(run);
                    }
                    lineIdx++;
                }
            }
            else if (TextIfEmptyIsNull)
            {
                Width = 0;
                combinedHeight = DefaultParagraphFont.Size;
                var run = CreateTextRun(this, "", -1);
                Runs.Add(run);
            }
            Height = combinedHeight;
        }

        protected double CalculatePrevWidthBasedOnAlignment(double lineDist)
        {
            double prevWidth = 0;
            if (HorizontalAlignment == TextAlignment.Center)
            {
                //Calculate difference in widths and split to get offset between leftmost position and current line
                prevWidth = lineDist / 2;
            }
            else if (HorizontalAlignment == TextAlignment.Right)
            {
                //Note that the actual bounds with the space will be outside max bounds.
                //This appears to be how excel does it
                prevWidth = lineDist;
            }

            return prevWidth;
        }

        protected void SetHorizontalAlignment(double widthOfLargestLine)
        {
            if (HorizontalAlignment == TextAlignment.Center)
            {
                //Bounds of the paragraph should be bounds of the text itself.
                //Therefore we must know the starting point to set accurate left and offset from left.
                Left = GetAlignmentHorizontal(HorizontalAlignment) - (widthOfLargestLine / 2);
            }
            else
            {
                //Bounds of the paragraph should be bounds of the text itself.
                //Therefore we must know the starting point to set accurate left and offset from left.
                Left = 0;
            }
        }


        void ImportStyles()
        {
            foreach (var run in Runs)
            {
                if (run.OriginalRtIdx > -1)
                {
                    var rt = _layoutSystem.InputFragments[run.OriginalRtIdx].RichTextOptions;
                    if (rt is RichTextFormatDrawing)
                    {
                        //Import drawing data
                        run.ImportRichTextData((RichTextFormatDrawing)rt);
                    }
                    else if (rt is IRichTextFormatSimple)
                    {
                        //Import basic/cell data
                        run.ImportRichTextData((IRichTextFormatSimple)rt);
                    }
                    else
                    {
                        //Import only essential font data
                        run.ImportFontData((IFontFormatBase)rt);
                    }
                }
            }
        }

        public void AddRichText(IRichTextFormatSimple richText)
        {
            //TODO: Fix superScript/subScript should apply baseLine changes appropriately

            AddRichTextBase(richText);
            WrapTextFragmentsAndGenerateTextRuns();
            ImportStyles();
        }

        public void AddRichText(IRichTextFormatDrawing richText)
        {
            //adjust size in accordance with baseline
            richText.Size = richText.Baseline == 0 ? richText.Size : (float)(richText.Size * (1 - (Math.Abs(richText.Baseline) / 100)));

            AddRichTextBase(richText);
            WrapTextFragmentsAndGenerateTextRuns();
            ImportStyles();
        }

        public void AddText(string text)
        {
            ImportLinesAndTextRunsBase(text);
            ImportStyles();
        }

        /// <summary>
        /// Wraps the text again and regenerates the text runs, e.g. after the parent text body has switched to stacked text.
        /// </summary>
        public void Relayout()
        {
            WrapTextFragmentsAndGenerateTextRuns();
            ImportStylesForNewText();
        }

        protected abstract TextRunRenderItem CreateTextRun(BoundingBox parent, string displayText, int origRtIdx);

        public void SetNewText(string value)
        {
            _textFragments[0].Text = value;
            while (_textFragments.Count > 1) _textFragments.RemoveAt(1);
            WrapTextFragmentsAndGenerateTextRuns();
            ImportStylesForNewText();
        }

        /// <summary>
        /// Imports the font and fill of the text runs after they have been created again, by <see cref="SetNewText(string)"/> or <see cref="Relayout"/>.
        /// </summary>
        protected virtual void ImportStylesForNewText()
        {
            if (Runs.Count != 0)
            {
                ImportStyles();
            }
        }

        List<char> _additionalWrappingChars = new List<char>();

        /// <summary>
        /// By default EPPlus only wraps on spaces ` ` for additional wrapping on e.g. `-` this function can be used
        /// </summary>
        /// <param name="additionalChars"></param>
        public void AddAdditionalWrappingChars(char[] additionalChars)
        {
            _additionalWrappingChars.AddRange(additionalChars);
        }

        /// <summary>
        /// By default EPPlus only wraps on spaces ` `
        /// This function removes additional wrapping chars added
        /// </summary>
        /// <param name="additionalChars"></param>
        public void RemoveAdditionalWrappingChars(char[] additionalChars)
        {
            foreach(var c in additionalChars)
            {
                if(_additionalWrappingChars.Contains(c))
                {
                    _additionalWrappingChars.Remove(c);
                }
            }
        }
    }
}
