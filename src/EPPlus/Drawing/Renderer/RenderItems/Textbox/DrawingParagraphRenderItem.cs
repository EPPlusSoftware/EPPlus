using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.Export.ImageRenderer.RenderItems.Shared;
using EPPlus.Fonts.OpenType.Integration.DataHolders;
using EPPlus.Fonts.OpenType.TextShaping;
using EPPlus.Fonts.OpenType.Utils;
using EPPlus.Graphics;
using EPPlusImageRenderer.RenderItems;
using OfficeOpenXml.Drawing.Chart.Style;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.Interfaces.Fonts;
using OfficeOpenXml.Style;
using System;
using System.Drawing;

namespace OfficeOpenXml.Drawing.Renderer.TextBox
{
    internal class DrawingParagraphRenderItem : ParagraphRenderItem
    {
        /// <summary>
        /// Create basic empty paragraph
        /// </summary>
        /// <param name="renderContext"></param>
        /// <param name="textBody"></param>
        /// <param name="parent"></param>
        public DrawingParagraphRenderItem(RenderContext renderContext, DrawingTextBody textBody, BoundingBox parent)
      : base(renderContext, parent, textBody)
        {
            DefaultParagraphFont = new FontFormatBase(textBody._defaultFont);
            ResolveDefaultParagraphFont(textBody);
            ParagraphLineSpacing = GetParagraphLineSpacingInPoints(100, RenderContext.GetMeasurementShaperForFamily(DefaultParagraphFont.Family, DefaultParagraphFont.SubFamily), DefaultParagraphFont.Size);
        }

        /// <summary>
        /// Create paragraph and import a singular text/richText
        /// </summary>
        /// <param name="renderContext"></param>
        /// <param name="textBody"></param>
        /// <param name="parent"></param>
        /// <param name="text"></param>
        public DrawingParagraphRenderItem(RenderContext renderContext, DrawingTextBody textBody, BoundingBox parent, string text)
           : this(renderContext, textBody, parent)
        {
            DefaultParagraphFont = new FontFormatBase(textBody._defaultFont);
            ResolveDefaultParagraphFont(textBody);
            ImportLinesAndTextRunsDefault(text);
        }

        /// <summary>
        /// Create paragraph and import all textruns from ExcelDrawingParagraph
        /// </summary>
        /// <param name="renderContext"></param>
        /// <param name="textBody"></param>
        /// <param name="parent"></param>
        /// <param name="p"></param>
        /// <param name="textIfEmpty"></param>
        public DrawingParagraphRenderItem(RenderContext renderContext, DrawingTextBody textBody, BoundingBox parent, ExcelDrawingParagraph p, string textIfEmpty = null)
            : base(renderContext, parent, textBody, false)
        {
            IsFirstParagraph = p!=null && p == p._paragraphs[0];
            DefaultParagraphFont = new FontFormatBase(textBody._defaultFont);
            ImportStyleInfo(textBody, p);
            HorizontalAlignment = (TextAlignment)(int)p.HorizontalAlignment;
            ImportMarginAndIndent(p);

            if(p.DefaultRunProperties.Size < 0)
            {
                DefaultParagraphFont = new FontFormatBase(textBody._defaultFont);
            }
            else
            {
                var measureFont = p.DefaultRunProperties.GetMeasureFont(textBody._defaultFont);
                measureFont.FontFamily = DrawingTextBody.ResolveThemeFont(textBody.Theme, measureFont.FontFamily);
                //Ensure the default font is corrected by default run props
                //Neccesary for e.g. the test "LineChartSvgTests.GenerateSimplestChart
                ((DrawingTextBody)ParentTextBody)._defaultFont = measureFont;

                DefaultParagraphFont = new FontFormatBase(measureFont);
            }

            ResolveDefaultParagraphFont(textBody);
            ImportLineSpacing(p.LineSpacing.LineSpacingType, p.LineSpacing.Value);

            ImportLinesAndTextRuns(p, textIfEmpty);
        }

        /// <summary>
        /// Replaces a theme font reference, such as +mn-lt, in the default font with the typeface of the theme.
        /// </summary>
        private void ResolveDefaultParagraphFont(DrawingTextBody textBody)
        {
            if (DefaultParagraphFont != null)
            {
                DefaultParagraphFont.Family = DrawingTextBody.ResolveThemeFont(textBody.Theme, DefaultParagraphFont.Family);
            }
        }

        private double GetParagraphLineSpacingInPoints(double spacingValue, ITextShaper fmExact, float fontSize)
        {
            if (_lsType == TextLineSpacing.Exactly)
            {
                if (IsFirstParagraph)
                {
                    LineSpacingAscendantOnly = spacingValue;
                }
                return spacingValue;
            }
            else
            {
                var multiplier = (spacingValue / 100);
                _lsMultiplier = multiplier;
                if (IsFirstParagraph)
                {
                    LineSpacingAscendantOnly = multiplier * fmExact.GetAscentInPoints(fontSize);
                }
                return multiplier * fmExact.GetLineHeightInPoints(fontSize);
            }
        }

        private void ImportLinesAndTextRuns(ExcelDrawingParagraph p, string textIfEmpty)
        {
            ParagraphRichText = new RichTextFormatBase(textIfEmpty, DefaultParagraphFont.Family, p.DefaultRunProperties.Size, p.DefaultRunProperties.Bold, p.DefaultRunProperties.Italic);

            if (HasNoText(p.TextRuns) && string.IsNullOrEmpty(textIfEmpty) == false)
            {
                ImportLinesAndTextRunsDefault(textIfEmpty, p.DefaultRunProperties);
            }
            else
            {
                //Log line positions and run sizes
                GenerateRichText(p.TextRuns);
                TextIfEmptyIsNull = string.IsNullOrEmpty(textIfEmpty);
                //Initalize and wrap textruns
                WrapTextFragmentsAndGenerateTextRuns();
                ImportStyles(p.TextRuns, p.DefaultRunProperties);
            }
        }


        /// <summary>
        /// A paragraph without runs, or with only empty runs (e.g. &lt;a:r&gt;&lt;a:t/&gt;&lt;/a:r&gt; in a legend's txPr), has no text of its own.
        /// </summary>
        private static bool HasNoText(ExcelDrawingTextRunCollection runs)
        {
            foreach (var r in runs)
            {
                if (string.IsNullOrEmpty(r.Text) == false) return false;
            }
            return true;
        }

        ExcelTextFont _fallbackFont;
        bool _hasFallbackStyle;
        internal void ImportLinesAndTextRunsDefault(string textIfEmpty, ExcelTextFont font = null)
        {
            _hasFallbackStyle = true;
            _fallbackFont = font;
            RichTextFormatSimple defaults = null;
            if(font != null)
            {
                defaults = new RichTextFormatSimple();

                //Capitalization and character spacing of the default run properties, e.g. cap="all" spc="100" from a chart style.
                textIfEmpty = font.GetCapitalizedText(textIfEmpty);
                defaults.SmallCaps = font.Capitalization == eTextCapsType.Small;
                defaults.Spacing = font.Spacing;

                defaults.Bold = font.Bold;
                defaults.Italic = font.Italic;
                defaults.FontColor = font.Fill.Color;
                defaults.UnderlineColor = font.UnderLineColor;
                defaults.StrikeType = (int)font.Strike;
                defaults.Text = textIfEmpty;
            }
            ImportLinesAndTextRunsBase(textIfEmpty, defaults);
            //Import RichText data to each run
            foreach (var run in Runs)
            {
                var textRun = (DrawingTextRunRenderItem)run;
                ImportStyleFallback(font, textRun);
            }
        }

        /// <summary>
        /// Log linebreak positions and sizes of the runs
        /// So that we can easily know what textfragment is on what line and what size it has later
        /// </summary>
        /// <param name="runs"></param>
        void GenerateRichText(ExcelDrawingTextRunCollection runs)
        {
            var lstOfRichText = runs.ExportToImageRendererFormat(((DrawingTextBody)ParentTextBody)._defaultFont);

            foreach (var rt in lstOfRichText)
            {

                //Added directly, not via AddRichTextBase, as ImportStyles relies on a 1:1 index
                //between the paragraph's text runs and the fragments, including empty runs.
                ApplyFontTarget(rt);
                _textFragments.Add(rt);
            }
        }

        private void ImportStyleInfo(DrawingTextBody textBody, ExcelDrawingParagraph p)
        {

            ExcelChartStyleColorManager colorManager = null;

            if (textBody._drawing != null)
            {
                if(textBody._drawing.DrawingType is eDrawingType.Shape)
                {
                    colorManager = textBody._drawing.As.Shape.ThemeStyles?.FontReference.Color;
                }
                else if(textBody._drawing.DrawingType is eDrawingType.Chart)
                {
                    //Do nothing. Indivdual parts of the chart have different defaults. Let the chart part that created this textbox set its fill instead.
                }
            }

            Color? defaultTextColor = null;
            //var defaultFontColor = textBody.Theme.ObjectDefaults.TextDefinition.DefaultTextBody.Paragraphs[0].DefaultRunProperties.Fill.Color;
            ////Set to hardcoded fallback only if parent doesn't have color
            //if (defaultFontColor == Color.Empty)
            //{
            //    defaultTextColor = textBody.Theme.ColorScheme.GetColorByEnum(eSchemeColor.Text1).GetColor();
            //}

            //If this paragraph has defaults of its own enter here
            if (p.DefaultRunProperties.Fill != null && p.DefaultRunProperties.Fill.IsEmpty == false)
            {
                if (IsFirstParagraph)
                {
                    if (p.DefaultRunProperties.Fill != null)
                    {
                        Style.SetDrawingPropertiesFill(textBody.Theme, p.DefaultRunProperties.Fill, colorManager, UserSpaceSettings.ObjectBoundingBox, defaultTextColor);
                    }
                }
                else
                {
                    //Drawingproperties has fallback to firstDefault but excel does not display it so we should not either.
                    if (p.DefaultRunProperties != p._paragraphs.FirstDefaultRunProperties)
                    {
                        Style.SetDrawingPropertiesFill(textBody.Theme, p.DefaultRunProperties.Fill, colorManager, UserSpaceSettings.ObjectBoundingBox, defaultTextColor);
                    }
                    else
                    {
                        Style.SetDrawingPropertiesFill(textBody.Theme, p._paragraphs.FirstDefaultRunProperties.Fill, colorManager, UserSpaceSettings.ObjectBoundingBox, defaultTextColor);
                    }
                }
            }
            else
            {
                if(p._paragraphs.Count != 0)
                {
                    //Fallback to the defaults of the first paragraph
                    if (p._paragraphs[0].DefaultRunProperties != null && p._paragraphs[0].DefaultRunProperties.Fill != null && p._paragraphs[0].DefaultRunProperties.Fill.IsEmpty == false)
                    {
                        ExcelDrawingFill fill;
                        if (p.DefaultRunProperties.Fill != null)
                        {
                            //If possible use theme defaults using the fill of the current paragraph
                            fill = p.DefaultRunProperties.Fill;
                        }
                        else
                        {
                            //Otherwise use the default fill of the first paragraph
                            fill = p._paragraphs[0].DefaultRunProperties.Fill;
                        }
                        Style.SetDrawingPropertiesFill(textBody.Theme, p.DefaultRunProperties.Fill, colorManager, UserSpaceSettings.ObjectBoundingBox, defaultTextColor);
                    }
                    else if(p.DefaultRunProperties.Fill != null && p.DefaultRunProperties.Fill.IsEmpty==false)
                    {
                        Style.SetDrawingPropertiesFill(textBody.Theme, p.DefaultRunProperties.Fill, colorManager, UserSpaceSettings.ObjectBoundingBox, defaultTextColor);
                    }
                    else
                    {
                        if(textBody._drawing.DrawingType is eDrawingType.Shape)
                        {
                            //Happens for shapes with color managers that have paragraphs
                            Style.SetDrawingPropertiesFill(textBody.Theme, p.DefaultRunProperties.Fill, colorManager, UserSpaceSettings.ObjectBoundingBox, defaultTextColor);
                        }
                    }
                }
            }
        }

        private void ImportMarginAndIndent(ExcelDrawingParagraph p)
        {
            var indent = 48 * p.IndentLevel;
            LeftMargin = p.LeftMargin + p.Indent + indent;
            RightMargin = p.RightMargin;

            LeftMargin = LeftMargin.PixelToPoint();
            RightMargin = RightMargin.PixelToPoint();

            _alignment = (TextAlignment)p.HorizontalAlignment;
            LeftMargin = LeftMargin.PixelToPoint();
            RightMargin = RightMargin.PixelToPoint();
        }

        private void ImportAlignment(bool isAutoSize, double maxWidth, double parentWidth)
        {
            //if (isAutoSize == false)
            //{
                //Bounds.Left = 0;
                //Bounds.Width = ParentMaxWidth;

                ////Left is equal to left Paragraph margin
                ////Textbody or Textbox are assumed to handle shape/chart margins
                ////Paragraph handles only indentations/margins that is applied ON TOP of those margins
                ////Paragraph left is the exact position where the text itself starts on the left
                //Bounds.Left = GetAlignmentHorizontal(TextAlignment.Left);
                //if (HorizontalAlignment == TextAlignment.Center)
                //{
                //    //Center is a bit strange the bounds really are the same as left or right aligned
                //    //It doesn't truly matter as only left min and right max play a role
                //    _centerAdjustment = GetAlignmentHorizontal(HorizontalAlignment);
                //}
                //Bounds.Width = parentWidth - RightMargin - LeftMargin;
            //}
        }

        private void ImportLineSpacing(eDrawingTextLineSpacing lsType, double lineSpacingValue)
        {
            _lsType = (TextLineSpacing)lsType;
            var shaper = RenderContext.GetMeasurementShaper(DefaultParagraphFont);

            ParagraphLineSpacing = GetParagraphLineSpacingInPoints(
                lineSpacingValue,
                shaper,
                DefaultParagraphFont.Size);
        }

        protected override void ImportStylesForNewText()
        {
            if (_hasFallbackStyle == false)
            {
                base.ImportStylesForNewText();
                return;
            }
            foreach (var run in Runs)
            {
                ImportStyleFallback(_fallbackFont, (DrawingTextRunRenderItem)run);
            }
        }

        void ImportStyleFallback(ExcelTextFont font, DrawingTextRunRenderItem run)
        {
            if (font != null)
            {
                //IF there is a default ExcelTextFont use it
                //TODO MONDAY: When generating text the rtFormats are not added to input fragments correctly
                run.ImportExcelTextFont(font, DefaultParagraphFont);
            }
            else
            {
                //If not use the default for the whole paragraph (potentially user specified)
                run.ImportFontData(DefaultParagraphFont);
            }
        }

        void ImportStyles(ExcelDrawingTextRunCollection textRuns, ExcelTextFont font)
        {
            //Import RichText data to each run
            foreach (var run in Runs)
            {
                var textRun = (DrawingTextRunRenderItem)run;

                if (textRuns.Count != 0 && run.OriginalRtIdx != -1)
                {
                    //Import existing textrun
                    textRun.ImportTextRunBase(textRuns[run.OriginalRtIdx], _layoutSystem.InputFragments[run.OriginalRtIdx].RichTextOptions);
                }
                else
                {
                    //Import default properties or fallback font
                    ImportStyleFallback(font, textRun);
                }
            }
        }
        protected override TextRunRenderItem CreateTextRun(BoundingBox parent, string displayText, int origRtIdx)
        {
            return new DrawingTextRunRenderItem(this, displayText, origRtIdx);
        }

        public override RenderItem Clone()
        {
            throw new NotImplementedException();
        }
    }
}
