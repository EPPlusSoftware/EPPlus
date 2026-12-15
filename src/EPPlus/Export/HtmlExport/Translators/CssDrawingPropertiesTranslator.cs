using EPPlus.Export.Utils;
using EPPlus.Fonts.OpenType.Utils;
using EPPlus.Graphics;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Export.HtmlExport.CssCollections;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OfficeOpenXml.Export.HtmlExport.Translators
{
    /// <summary>
    /// The css properties of a chart or shape exported as svg: position and size.
    /// Borders, fills and effects are part of the svg, so no border is added in css.
    /// </summary>
    internal class CssDrawingPropertiesTranslator : TranslatorBase
    {

        double _width;
        double _height;
        BoundingBox _bounds;
        HtmlSvgDrawing _drawing;
        internal CssDrawingPropertiesTranslator(HtmlSvgDrawing d)
        {
            _width = d.Drawing.GetPixelWidth();
            _height = d.Drawing.GetPixelHeight();
            _bounds = d.Drawing.GetBoundingBox();
            _drawing = d;
            var overflow = d.Overflow;
            if (overflow != null && overflow.IsEmpty == false)
            {
                //The svg is larger than the drawing where its content reaches outside it, see HtmlSvgDrawing.Overflow.
                _width = HtmlDrawingSvg.GetExpandedSize(_bounds.Width, overflow.Left + overflow.Right);
                _height = HtmlDrawingSvg.GetExpandedSize(_bounds.Height, overflow.Top + overflow.Bottom);
            }
        }

        internal override List<Declaration> GenerateDeclarationList(TranslatorContext context)
        {
            if (context.Drawings.Position == eDrawingPosition.Relative)
            {
                if (_bounds.Left != 0)
                {
                    AddDeclaration("left", $"{_bounds.Left.PointToPixel():F0}px");
                }
                if (_bounds.Top != 0)
                {
                    AddDeclaration("top", $"{_bounds.Top.PointToPixel():F0}px");
                }
            }
            else if (context.Drawings.Position == eDrawingPosition.Absolute)
            {
                AddDeclaration("position", $"{context.Drawings.Position.ToString().ToLower()}");
                _drawing.Drawing.GetPositionSize();
                double left = _drawing.Drawing.GetPixelLeft(_drawing.Range._fromCol - 1);
                double top = _drawing.Drawing.GetPixelTop(_drawing.Range._fromRow - 1);
                
                AddDeclaration("left", $"{left:F0}px");
                AddDeclaration("top", $"{top:F0}px");
            }

            if (context.Drawings.KeepOriginalSizeOnPictures == false)
            {
                if (_width != _bounds.Width)
                {
                    AddDeclaration("max-width", $"{_width:F0}px");
                }
                if (_height != _bounds.Height)
                {
                    AddDeclaration("max-height", $"{_height:F0}px");
                }
            }


            return declarations;
        }

    }
}
