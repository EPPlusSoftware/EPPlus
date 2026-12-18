/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  03/14/2024         EPPlus Software AB           Epplus 7.1
 *************************************************************************************************/
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Export.HtmlExport.CssCollections;
using System;
using System.Collections.Generic;

namespace OfficeOpenXml.Export.HtmlExport.Translators
{
    internal class CssImageTranslator : TranslatorBase
    {
        HtmlDrawing _p;
        string _encodedImage;
        internal ePictureType? type;
        bool isDrawing = false;
        int drawingId = 0;

        public CssImageTranslator(HtmlImage p)
        {
            _p = p;
            _encodedImage = ImageEncoder.EncodeImage(p, out type);
            drawingId = p.Picture.Id;
        }

        public CssImageTranslator(HtmlSvgDrawing d, HtmlDrawingSettings drawingSettings)
        {
            _p = d;
            _drawing = d;
            drawingId = d.Drawing.Id;
            isDrawing = true;
            var svg = HtmlDrawingSvg.Render(d, drawingSettings);
            if (svg == null)
            {
                //The drawing failed to render. type is left null, so no css is added for it.
                return;
            }
            //Percent-encoded instead of base64, which is smaller for svg.
            _dataUri = HtmlDrawingSvg.ToCssDataUri(svg);
            type = ePictureType.Svg;
        }
        /// <summary>
        /// The complete data uri of a drawing rendered to svg. Null for pictures, which use <see cref="_encodedImage"/>.
        /// </summary>
        string _dataUri;
        /// <summary>
        /// The drawing rendered to svg. Null for pictures.
        /// </summary>
        HtmlSvgDrawing _drawing;

        internal override List<Declaration> GenerateDeclarationList(TranslatorContext context)
        {
            if (_dataUri != null)
            {
                AddDeclaration("content", $"url('{_dataUri}')");
            }
            else
            {
                AddDeclaration("content", $"url('data:{GetContentType(type.Value)};base64,{_encodedImage}')");
            }

            //if (context.Drawings.Position != eDrawingPosition.DontSet)
            //{
            //   AddDeclaration("position", $"{context.Drawings.Position.ToString().ToLower()}");
            //}

            //if(isDrawing && context.Drawings.Position != eDrawingPosition.DontSet)
            //{
            //    AddDeclaration("position", $"{context.Drawings.Position.ToString().ToLower()}");
            //}

            //An svg that reaches outside the drawing is moved left and up by the overflow, so the drawing stays in place.
            var marginLeft = HtmlDrawingSvg.GetMargin(_p.FromColumnOff, context.Drawings.AddMarginLeft, _drawing?.Overflow?.Left ?? 0D);
            if (marginLeft != null)
            {
                AddDeclaration("margin-left", marginLeft);
            }

            var marginTop = HtmlDrawingSvg.GetMargin(_p.FromRowOff, context.Drawings.AddMarginTop, _drawing?.Overflow?.Top ?? 0D);
            if (marginTop != null)
            {
                AddDeclaration("margin-top", marginTop);
            }

            AddDeclaration("z-index", $"{drawingId}");

            return declarations;
        }

        private object GetContentType(ePictureType type)
        {
            switch (type)
            {
                case ePictureType.Ico:
                    return "image/vnd.microsoft.icon";
                case ePictureType.Jpg:
                    return "image/jpeg";
                case ePictureType.Svg:
                    return "image/svg+xml";
                case ePictureType.Tif:
                    return "image/tiff";
                default:
                    return $"image/{type}";
            }
        }
    }
}
