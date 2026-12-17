using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.DrawingRenderer.RenderItems.SvgItem;
using EPPlus.Export.ImageRenderer.RenderItems.Shared;
using EPPlus.Fonts.OpenType.Integration.DataHolders;
using EPPlus.Fonts.OpenType.TextShaping;
using EPPlus.Graphics;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Style.Font;
using OfficeOpenXml.Drawing.Theme;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Text;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Interfaces.Fonts;
using OfficeOpenXml.Style;
using OfficeOpenXml.Style.XmlAccess;
using OfficeOpenXml.Utils.String;
using System;
using System.Globalization;
using System.Linq;
using static System.Net.Mime.MediaTypeNames;
namespace OfficeOpenXml.Drawing.Renderer.TextBox
{
    public class DrawingTextBody : RenderTextBody
    {
        internal ExcelDrawing _drawing;
        internal MeasurementFont _defaultFont;
        internal ExcelTheme Theme { get; private set; }

        public DrawingTextBody(RenderContext renderContext, ExcelDrawing drawing, BoundingBox parent, MeasurementFont defaultFont, bool autoSize, bool clampedToParent = false) : base(renderContext, parent, autoSize)
        {
            Init(drawing, defaultFont);
            MaxWidth = parent.Width;
            MaxHeight = parent.Height;
        }
        public DrawingTextBody(RenderContext renderContext, ExcelDrawing drawing, BoundingBox parent, MeasurementFont defaultFont, double left, double top, double maxWidth, double maxHeight, bool clampedToParent = false, bool autoSize = false) : base(renderContext, parent, autoSize)
        {
            Init(drawing, defaultFont);
            Left = left;
            Top = top;
            Width = maxWidth;
            Height = maxHeight;
            MaxWidth = maxWidth;
            MaxHeight = maxHeight;
        }

        private void Init(ExcelDrawing drawing, MeasurementFont defaultFont)
        {
            _drawing = drawing;
            Theme = drawing is ExcelChart chart ? chart.GetRenderTheme() : drawing._drawings.Worksheet.Workbook.ThemeManager.GetOrCreateTheme();
            //Work on a copy. Callers pass shared instances (e.g. the static DefaultFonts), which must not be changed.
            _defaultFont = defaultFont == null
                ? new MeasurementFont()
                : new MeasurementFont { FontFamily = defaultFont.FontFamily, Size = defaultFont.Size, Style = defaultFont.Style };
            if (string.IsNullOrEmpty(_defaultFont.FontFamily))
            {
                _defaultFont.FontFamily = Theme.FontScheme.MinorFont.FirstOrDefault(x => x is ExcelDrawingFontSpecial fs && fs.Type == eFontType.Latin)?.Typeface ?? "Aptos Narrow";
            }
            //Always substitute, also when the caller supplied the family.
            _defaultFont.FontFamily = RenderContext.GetFamilyForTarget(ResolveThemeFont(Theme, _defaultFont.FontFamily));
        }

        /// <summary>
        /// Returns the typeface for a theme font reference, such as +mn-lt for the minor latin font.
        /// Other names are returned unchanged.
        /// </summary>
        internal static string ResolveThemeFont(ExcelTheme theme, string family)
        {
            if (string.IsNullOrEmpty(family))
            {
                return family;
            }
            var code = family.Replace(" ", "");
            if (code.Length == 0 || code[0] != '+')
            {
                return family;
            }
            var ret = theme?.GetFontByCode(code);
            //A theme override may refer back to the theme font, so fall back to the workbook theme.
            if (IsThemeFontCode(ret) && theme?._wb != null)
            {
                ret = theme._wb.ThemeManager.GetOrCreateTheme().GetFontByCode(code);
            }
            return IsThemeFontCode(ret) ? "Aptos Narrow" : ret;
        }

        private static bool IsThemeFontCode(string family)
        {
            return string.IsNullOrWhiteSpace(family) || family.TrimStart()[0] == '+';
        }

        public void ImportParagraph(ExcelDrawingParagraph item, double startingY, string text = null, bool applyDefaultMargins = false)
        {
            bool isFirst = Paragraphs.Count == 0;
            Text = text;
            var paragraph = CreateParagraph(this, item, this, text);
            paragraph.Name = $"Paragraph{Paragraphs.Count}";
            paragraph.Top = startingY;

            if (AutoSize)
            {
                if (Paragraphs.Count == 0)
                {
                    Height = paragraph.Height;
                    if (Height == 0)
                    {
                        Height = 3d;
                    }
                }
                else
                {
                    Height += paragraph.Height;
                }

                if (Width < paragraph.Width || (Width == MaxWidth && Paragraphs.Count == 0))
                {
                    Width = paragraph.Width;
                }
            }
            Paragraphs.Add(paragraph);
            RecalculateParagraphs();
        }
        public void AddParagraph(string text, ExcelDrawingParagraph paragraph)
        {
            if (paragraph == null)
            {
                AddParagraph(text);
            }
            else
            {
                ImportParagraph(paragraph, 0, text);
            }
        }
        //Horizontal alignment should technically be set directly in paragraph
        //But as the text is not measured until a paragraph has been imported an autosized textbody
        //does not know its maximum size until all its paragraphs has been imported
        //thus after all have we need to adjust.
        //The alternative would be to perform the performance heavy measurement twice.
        internal void SetHorizontalAlignmentPosition()
        {
            foreach (var p in Paragraphs)
            {
                switch (p.HorizontalAlignment)
                {
                    case TextAlignment.Left:
                        p.Left = 0;
                        break;
                    case TextAlignment.Center:
                        p.Left = (Width / 2) - (p.Width / 2);
                        break;
                    case TextAlignment.Right:
                        p.Left = Right - p.Width;
                        break;
                    case TextAlignment.Distributed:
                    case TextAlignment.Justified:
                    case TextAlignment.JustifiedLow:
                    case TextAlignment.ThaiDistributed:
                        p.Left = 0;                    //TODO: Set left for now as we do not support distributed spacing yet
                        break;
                }
            }
        }

        internal TextAlignment TranslateHorizontalPosition(ExcelHorizontalAlignment alignment)
        {
            switch (alignment)
            {
                case ExcelHorizontalAlignment.Left:
                    return TextAlignment.Left;
                case ExcelHorizontalAlignment.Center:
                    return TextAlignment.Center;
                case ExcelHorizontalAlignment.Right:
                    return TextAlignment.Right;
                case ExcelHorizontalAlignment.Distributed:
                case ExcelHorizontalAlignment.CenterContinuous:
                case ExcelHorizontalAlignment.Justify:
                case ExcelHorizontalAlignment.General:
                default:
                    return TextAlignment.Left;          //TODO: Set left for now as we do not support distributed spacing yet
            }
        }

        internal virtual void ImportTextBodyAndParagraphs(ExcelTextBody body, ExcelHorizontalAlignment horizontalDefault = ExcelHorizontalAlignment.Left)
        {
            Text = null;
            VerticalAlignment = (TextAnchoringType)body.Anchor;

            //We already apply bounds top via the parent Transform
            double currentHeight = 0;
            double largestWidth = double.MinValue;

            body.GetInsetsInPoints(out double left, out double top, out double right, out double bottom);

            if (AutoSize == false)
            {
                LeftMargin = left;
                TopMargin = top;
                RightMargin = right;
                BottomMargin = bottom;

                MaxHeight = MaxHeight - top - bottom;
                MaxWidth = MaxWidth - left - right;
                Height = MaxHeight;
                Width = MaxWidth;
            }

            foreach (var paragraph in body.Paragraphs)
            {

                ImportParagraph(paragraph, currentHeight);
                var addedPara = Paragraphs.Last();

                currentHeight = addedPara.Bottom;
                largestWidth = Math.Max(largestWidth, addedPara.Width);
            }


            if (Paragraphs != null && Paragraphs.Count() > 0 && AutoSize)
            {
                Height = currentHeight;
            }

            //Ensure contentBounds are calculated and paragraphs don't overlap
            RecalculateParagraphs();

            //Alignment adjustment for e.g. ChartTitles one paragraph may be longer than another
            //Therefore as paragraphs have no awareness of eachother we must compare and adjust
            foreach (var paragraph in body.Paragraphs)
            {
                SetHorizontalAlignmentPosition();
            }

            Top = GetAlignmentVertical();

            //Style.FillColor = FontColorString;
        }

        internal DrawingParagraphRenderItem CreateParagraph(DrawingTextBody textBody, BoundingBox parent)
        {
            return new DrawingParagraphRenderItem(RenderContext, textBody, parent);
        }

        internal DrawingParagraphRenderItem CreateParagraph(DrawingTextBody textBody, ExcelDrawingParagraph paragraph, BoundingBox parent, string textIfEmpty = null)
        {
            return new DrawingParagraphRenderItem(RenderContext, textBody, parent, paragraph, textIfEmpty);
        }

        /// <summary>
        /// 
        /// </summary>
        /// <param name="parent"></param>
        /// <param name="textIfEmpty"></param>
        /// <returns></returns>
        protected override ParagraphRenderItem CreateParagraph(BoundingBox parent, string textIfEmpty = "")
        {
            return new DrawingParagraphRenderItem(RenderContext, this, parent, textIfEmpty);
        }

        protected override ParagraphRenderItem CreateParagraph(BoundingBox parent, IRichTextFormatSimple richText)
        {
            var paragraph = new SvgParagraphRenderItem(RenderContext, this, parent, richText);
            //paragraph.AddRichText(richText);
            return paragraph;
        }
        double _numberValue = double.NaN;
        ExcelFormatTranslator _nf = null;
        FontFormatBase _numberFont = null;
        string _numberTargetFamily = null;
        /// <summary>
        /// Adds a numeric value that will be formatted according to the number format of the cell and rounded to fit the max width.
        /// A textbox containing a value can be a single paragraph-textrun only. 
        /// </summary>
        /// <param name="value"></param>
        /// <param name="nf"></param>
        /// <param name="maxWidth"></param>
        /// <param name="style"></param>
        /// <returns></returns>
        internal ParagraphRenderItem AddParagraph(double value, ExcelFormatTranslator nf, double maxWidth,
                                                  ExcelDrawingParagraph style = null)
        {
            _numberValue = value;
            _nf = nf;
            var mf = style != null && style.DefaultRunProperties.Size >= 0
                   ? style.DefaultRunProperties.GetMeasureFont(_defaultFont) : _defaultFont;
            var font = new FontFormatBase(mf);
            font.Family = ResolveThemeFont(Theme, font.Family);
            _numberFont = font;
            _numberTargetFamily = RenderContext.GetFamilyForTarget(font.Family);

            var chosen = GetFittingNumberText(maxWidth);
            if (style == null) AddParagraph(chosen); else ImportParagraph(style, 0, chosen);
            return Paragraphs[Paragraphs.Count - 1];
        }
        /// <summary>
        /// Formats the number with as many digits as fit in the width.
        /// The text is measured with the font it is drawn with, which depends on the font options of the render target.
        /// </summary>
        private string GetFittingNumberText(double maxWidth)
        {
            var drawnShaper = RenderContext.GetMeasurementShaperForFamily(_numberTargetFamily, _numberFont.SubFamily);

            string chosen = null;
            foreach (var s in NumberFitFormatter.GetCandidates(_numberValue, _nf))
            {
                chosen = s;
                if (drawnShaper.MeasureTextInPoints(s, _numberFont.Size) <= maxWidth)
                {
                    break;
                }
            }
            return chosen;
        }
        /// <summary>
        /// This method is used to set the maximum width of the text body and recalculate the paragraphs accordingly.
        /// Can be used to round values, if the text body contains numbers that will be rounded to fit within the new maximum width.
        /// Number are added using the <see cref="AddParagraph(double, ExcelFormatTranslator, double, ExcelDrawingParagraph)"/> method.
        /// </summary>
        /// <param name="newMaxWidth"></param>
        internal void ChangeMaxWidth(double newMaxWidth)
        {
            if (_nf != null)
            {
                Paragraphs[0].SetNewText(GetFittingNumberText(newMaxWidth));
                if (AutoSize)
                {
                    //The text is usually shorter now, so the text body must shrink with it to be centered correctly.
                    Width = Paragraphs[0].Width;
                }
            }
            else
            {
                MaxWidth = newMaxWidth;
                //Wrap the text again to the new width.
                foreach (var paragraph in Paragraphs)
                {
                    paragraph.Relayout();
                }
                RecalculateParagraphs();
            }
        }
    }
}
