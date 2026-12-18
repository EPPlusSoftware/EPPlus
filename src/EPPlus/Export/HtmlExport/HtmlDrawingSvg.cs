/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  15/12/2026         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using EPPlus.DrawingRenderer.Svg;
using EPPlus.Fonts.OpenType.Utils;
using OfficeOpenXml.Drawing;
using System;
using System.Globalization;
using System.Net;
using System.Text;

namespace OfficeOpenXml.Export.HtmlExport
{
    /// <summary>
    /// Renders charts and shapes to svg for the html export, with the drawing settings of the export.
    /// </summary>
    internal static class HtmlDrawingSvg
    {
        /// <summary>
        /// Renders the drawing to svg with <see cref="HtmlDrawingSettings.SvgOptions"/> and <see cref="HtmlDrawingSettings.UseFallbackForUnsupportedChartTypes"/>,
        /// and sets <see cref="HtmlSvgDrawing.Overflow"/> to how far the svg reaches outside the drawing.
        /// Returns null if the drawing fails to render, unless <see cref="HtmlDrawingSettings.ThrowOnDrawingRenderError"/> is set.
        /// </summary>
        internal static string Render(HtmlSvgDrawing d, HtmlDrawingSettings settings)
        {
            d.Overflow = new SvgOverflow();
            try
            {
                var o = new SvgRenderOptions();
                if (settings != null)
                {
                    // The export-wide setting first, so SvgOptions can still change it for drawings.
                    o.SubstituteWebFonts = settings.SubstituteWebFonts;
                    settings.SvgOptions?.Invoke(o);
                    o.UseFallbackForUnsupportedChartTypes = settings.UseFallbackForUnsupportedChartTypes;
                    // The drawing is placed in the cells with its own size.
                    o.Width = null;
                    o.Height = null;
                }
                var svg = d.Drawing.ToSvg(o, out SvgOverflow overflow);
                d.Overflow = overflow ?? new SvgOverflow();
                return svg;
            }
            catch (Exception) when (settings == null || settings.ThrowOnDrawingRenderError == false)
            {
                return null;
            }
        }

        /// <summary>
        /// Gets the value of the margin-left or margin-top declaration of a drawing: the offset of the drawing in its cell when margins are added,
        /// minus the part of the svg that is outside the drawing on that side, so the drawing itself stays in place.
        /// Returns null when the margin is zero.
        /// </summary>
        /// <param name="offsetEmu">The offset of the drawing in its first cell, in EMU</param>
        /// <param name="addMargin">If the offset is added as a margin</param>
        /// <param name="overflowPoints">How far the svg reaches outside the drawing on the side, in points</param>
        internal static string GetMargin(int offsetEmu, bool addMargin, double overflowPoints)
        {
            double px = addMargin ? offsetEmu / ExcelDrawing.EMU_PER_PIXEL : 0;
            px -= overflowPoints.PointToPixel();
            if (Math.Abs(px) < 0.0005) return null;
            return px.ToString("0.###", CultureInfo.InvariantCulture) + "px";
        }

        /// <summary>
        /// The size of the svg of a drawing in pixels when it reaches outside the drawing, as the svg renderer writes its width and height.
        /// </summary>
        /// <param name="sizePoints">The width or height of the drawing in points</param>
        /// <param name="overflowPoints">The overflow on both sides in points</param>
        internal static double GetExpandedSize(double sizePoints, double overflowPoints)
        {
            return Math.Ceiling((sizePoints + overflowPoints).PointToPixel() - 0.001);
        }

        /// <summary>
        /// The alternative text of the drawing: its description (alt text in Excel), otherwise its name.
        /// </summary>
        internal static string GetAlternativeText(ExcelDrawing drawing)
        {
            var text = drawing.Description;
            if (string.IsNullOrEmpty(text)) text = drawing.Name;
            if (string.IsNullOrEmpty(text)) text = "Drawing";
            return text;
        }

        /// <summary>
        /// Returns the svg as a data uri for a single-quoted css url(), percent-encoded instead of base64.
        /// Only the characters that have a meaning in a data uri or a single-quoted css string are encoded (double quotes and parentheses are kept, as browsers accept them in a quoted url),
        /// which is smaller than base64 (about 15% for a chart with embedded fonts, more without). Characters outside ASCII are encoded as UTF-8.
        /// </summary>
        internal static string ToCssDataUri(string svg)
        {
            var sb = new StringBuilder(svg.Length + svg.Length / 8 + 32);
            sb.Append("data:image/svg+xml,");
            var bytes = new byte[4];
            for (int i = 0; i < svg.Length; i++)
            {
                var c = svg[i];
                if (c > 0x20 && c < 0x7F && c != '%' && c != '#' && c != '<' && c != '>' && c != '\'' && c != '\\')
                {
                    sb.Append(c);
                }
                else if (c == ' ')
                {
                    sb.Append("%20");
                }
                else
                {
                    //Surrogate pairs are encoded together.
                    var count = char.IsHighSurrogate(c) && i + 1 < svg.Length ? 2 : 1;
                    var n = Encoding.UTF8.GetBytes(svg, i, count, bytes, 0);
                    for (int b = 0; b < n; b++)
                    {
                        sb.Append('%').Append(bytes[b].ToString("X2"));
                    }
                    i += count - 1;
                }
            }
            return sb.ToString();
        }

        /// <summary>
        /// Encodes a value for a double-quoted html attribute. The html writer writes attribute values as they are.
        /// </summary>
        internal static string EncodeAttribute(string value)
        {
            return WebUtility.HtmlEncode(value);
        }
    }
}
