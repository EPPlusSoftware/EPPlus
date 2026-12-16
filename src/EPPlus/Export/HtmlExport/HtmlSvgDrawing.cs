using EPPlus.DrawingRenderer.Svg;
using OfficeOpenXml.Drawing;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OfficeOpenXml.Export.HtmlExport
{
    internal class HtmlSvgDrawing : HtmlDrawing
    {
        public ExcelDrawing Drawing;
        /// <summary>
        /// How far the svg of the drawing reaches outside the drawing, set when the drawing is rendered.
        /// The svg is moved left and up by the overflow, so the drawing itself stays in place.
        /// </summary>
        internal SvgOverflow Overflow = new SvgOverflow();

    }
}
