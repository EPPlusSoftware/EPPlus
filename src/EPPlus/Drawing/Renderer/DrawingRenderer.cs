/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  27/11/2025         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/

using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.DrawingRenderer.RenderItems.Textbox;
using EPPlus.DrawingRenderer.Svg;
using EPPlus.Export.ImageRenderer.RenderItems.Shared;
using EPPlus.Export.ImageRenderer.Utils;
using EPPlus.Export.Utils;
using EPPlus.Fonts.OpenType;
using EPPlus.Fonts.OpenType.Integration;
using EPPlus.Fonts.OpenType.Integration.DataHolders;
using EPPlus.Graphics;
using OfficeOpenXml.Drawing.Theme;
using OfficeOpenXml.Export.HtmlExport;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Interfaces.Fonts;
using System.Collections.Generic;

namespace OfficeOpenXml.Drawing.Renderer
{
    internal abstract class DrawingRenderer 
    {
        internal DrawingRenderer(ExcelDrawing drawing, FontRenderTarget target = FontRenderTarget.Document)
            : this(drawing, target, target == FontRenderTarget.Web)
        {
        }

        /// <param name="drawing">The drawing to render.</param>
        /// <param name="target">The output kind text is laid out for.</param>
        /// <param name="substituteWebFonts">
        /// Whether fonts are substituted for the web before measuring. False when the fonts are embedded
        /// in the output, so text is measured with the requested font. Has no effect unless the target
        /// is <see cref="FontRenderTarget.Web"/>.
        /// </param>
        internal DrawingRenderer(ExcelDrawing drawing, FontRenderTarget target, bool substituteWebFonts)
            : this(drawing, target, substituteWebFonts, FontResolutionMode.Default)
        {
        }

        /// <summary>
        /// Creates a renderer for svg output with the font options of <paramref name="options"/>: the web
        /// target, web font substitution only without embedded fonts and when
        /// <see cref="SvgRenderOptions.SubstituteWebFonts"/> is set, and fonts resolved
        /// for embedding (<see cref="FontResolutionMode.WebEmbedded"/>) or for referencing by name
        /// (<see cref="FontResolutionMode.WebByName"/>).
        /// The drawing is laid out for <see cref="SvgRenderOptions.Width"/> and <see cref="SvgRenderOptions.Height"/> when they are set.
        /// </summary>
        internal DrawingRenderer(ExcelDrawing drawing, SvgRenderOptions options)
            : this(drawing,
                   FontRenderTarget.Web,
                   !options.EmbedFonts && options.SubstituteWebFonts,
                   options.EmbedFonts ? FontResolutionMode.WebEmbedded : FontResolutionMode.WebByName)
        {
            Bounds = drawing.GetBoundingBox(options);
        }

        /// <param name="drawing">The drawing to render.</param>
        /// <param name="target">The output kind text is laid out for.</param>
        /// <param name="substituteWebFonts">Whether fonts are substituted for the web before measuring.</param>
        /// <param name="resolutionMode">How a requested font is resolved to the font text is measured with.</param>
        internal DrawingRenderer(ExcelDrawing drawing, FontRenderTarget target, bool substituteWebFonts, FontResolutionMode resolutionMode)
        {
            Drawing = drawing;
            Bounds = drawing.GetBoundingBox();

            var wb = drawing._drawings.Worksheet.Workbook;
            Theme = drawing is OfficeOpenXml.Drawing.Chart.ExcelChart chart ? chart.GetRenderTheme() : wb.ThemeManager.GetOrCreateTheme();
            RenderContext = wb.RenderContext.ForTarget(target, substituteWebFonts, resolutionMode);
            ShapeDefaultFont = new RichTextFormatDrawing();
            if (drawing is ExcelShapeBase shapeBase)
            {
                //A shape uses the minor theme font unless a typeface is set. Theme font references such as +mn-lt are resolved before the target substitution.
                var latinFont = string.IsNullOrEmpty(shapeBase.Font.LatinFont) ? "+mn-lt" : shapeBase.Font.LatinFont;
                var family = RenderContext.GetFamilyForTarget(Theme.ResolveFontName(latinFont));
                var importFont = shapeBase.Font;
                ShapeDefaultFont.Family = family;
                ShapeDefaultFont.FontColor = importFont.Color;
                ShapeDefaultFont.Bold = importFont.Bold;
                ShapeDefaultFont.Italic = importFont.Italic;
                ShapeDefaultFont.StrikeType = (eDrawingStrikeType)importFont.Strike;
                ShapeDefaultFont.Baseline = importFont.Baseline;
                ShapeDefaultFont.Capitalization = (int)importFont.Capitalization;
                //An unset size is returned as int.MinValue. Shapes default to 11 points.
                var size = importFont.Size;
                ShapeDefaultFont.Size = size > 0 && float.IsNaN(size) == false ? size : global::OfficeOpenXml.Drawing.Renderer.Chart.DefaultFonts2007Style.Shape.Size;
                ShapeDefaultFont.Spacing = importFont.Spacing;
                ShapeDefaultFont.UnderlineColor = importFont.UnderLineColor;
                ShapeDefaultFont.UnderlineType = (eDrawingUnderLineType)importFont.UnderLine;
            }
        }


        internal DrawingRenderer()
        {
            //Drawing = drawing;
            //Bounds = drawing.GetBoundingBox();

            //var wb = drawing._drawings.Worksheet.Workbook;
            //Theme = wb.ThemeManager.GetOrCreateTheme();
        }

        internal readonly StyleCache _styleCache = new StyleCache();
        public ExcelDrawing Drawing { get; }
        public ExcelTheme Theme { get;}
        public ExcelWorkbook Workbook => Drawing._drawings.Worksheet.Workbook;
        //internal ITextMeasurer TextMeasurer { get; }
        internal RenderContext RenderContext { get; }
        public List<Transform> RenderItems { get; } = new List<Transform>();
        public List<Transform> DebugRenderItems { get; } = new List<Transform>();
        internal BoundingBox Bounds = new BoundingBox();

        internal RichTextFormatDrawing ShapeDefaultFont;
    }
}