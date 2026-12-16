using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.DrawingRenderer.RenderItems.Textbox;
using EPPlus.Graphics;
using OfficeOpenXml.Drawing.Renderer.TextBox;
using OfficeOpenXml.Interfaces.Drawing.Text;
using System;
using OfficeOpenXml.Style;

namespace OfficeOpenXml.Drawing.Renderer.RenderItems.Textbox
{
    public class DrawingTextContainer : TextContainer
    {
        /// <summary>
        /// Creates a text box at a given position.
        /// </summary>
        /// <param name="renderContext">The render context of the renderer creating the text box. Decides the font render target.</param>
        /// <param name="drawing">The drawing the text belongs to</param>
        /// <param name="parent">The parent the position is relative to</param>
        /// <param name="defaultFont">The font used where the text sets none</param>
        /// <param name="left">The left position in the parent</param>
        /// <param name="top">The top position in the parent</param>
        /// <param name="maxWidth">The width the text wraps at, or NaN for no limit</param>
        /// <param name="maxHeight">The maximum height, or NaN for no limit</param>
        internal DrawingTextContainer
          (
            RenderContext renderContext,
            ExcelDrawing drawing,
            BoundingBox parent,
            MeasurementFont defaultFont,
            double left, double top,
            double maxWidth, double maxHeight
          ):base(parent, renderContext, false)
        {
            Init(renderContext, drawing, maxWidth, maxHeight, defaultFont);
            Left = left;
            Top = top;
        }

        internal DrawingTextContainer(RenderContext renderContext, ExcelDrawing drawing, BoundingBox parent, MeasurementFont defaultFont, double maxWidth, double maxHeight)
            : base(parent, renderContext, false)
        {
            Init(renderContext, drawing, maxWidth, maxHeight, defaultFont);
        }

        private void Init(RenderContext renderContext, ExcelDrawing drawing, double maxWidth, double maxHeight, MeasurementFont defaultFont)
        {
            if (renderContext == null)
                throw new ArgumentNullException("renderContext");
            //The context must come from the renderer, not the workbook, so the render target is preserved.
            TextBody = new DrawingTextBody(renderContext, drawing, _marginGroup, defaultFont, true)
            {
                MaxWidth = maxWidth,
                MaxHeight = maxHeight
            };
        }

        /// <summary>
        /// Gets the text body as a <see cref="DrawingTextBody"/>.
        /// </summary>
        /// <returns>The text body</returns>
        public DrawingTextBody GetTextBody()
        {
            return (DrawingTextBody)_textBody;
        }

        internal void ImportTextBodyAndParagraphs(ExcelTextBody body, bool useDefaults = true, ExcelHorizontalAlignment horizontalDefault = ExcelHorizontalAlignment.Left)
        {
            double l, r, t, b;
            if (useDefaults)
            {
                body.GetInsetsOrDefaults(out l, out t, out r, out b);
            }
            else
            {
                body.GetInsetsInPoints(out l, out t, out r, out b);
            }
            LeftMargin = l;
            TopMargin = t;
            RightMargin = r;
            BottomMargin = b;

            ((DrawingTextBody)_textBody).ImportTextBodyAndParagraphs(body, horizontalDefault);
        }

        internal void ImportParagraph(ExcelDrawingParagraph item, double startingY, string text = null)
        {
            ((DrawingTextBody)_textBody).ImportParagraph(item, startingY, text);
        }
    }
}
