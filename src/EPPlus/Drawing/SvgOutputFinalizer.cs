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
using EPPlus.DrawingRenderer;
using EPPlus.Graphics;
using OfficeOpenXml.Interfaces.Fonts;
using System;
using System.Globalization;

namespace OfficeOpenXml.Drawing
{
    /// <summary>
    /// Completes an exported svg. Without a commercial license, or with a trial license, a caption is written in the bottom left corner of the drawing, without changing its size.
    /// </summary>
    internal static class SvgOutputFinalizer
    {
        const float FontSize = 7f;      //Points, as in the pdf export
        const double Margin = 3D;       //Points from the left and bottom edge of the drawing
        const string FontFamily = "Calibri";
        const string FontFamilyAttribute = "Calibri, Carlito, 'Liberation Sans', Arial, sans-serif";
        const string TextColor = "#808080";

        /// <summary>
        /// Inserts the caption as the last element of the svg, so it is drawn on top of the drawing.
        /// Returns the svg unchanged with a commercial license that is not a trial.
        /// </summary>
        /// <param name="svg">The rendered svg</param>
        /// <param name="bounds">The bounds the svg was rendered with, in points</param>
        /// <param name="renderContext">The context the drawing was measured with. Used to measure the caption.</param>
        /// <returns>The completed svg</returns>
        internal static string Complete(string svg, BoundingBox bounds, RenderContext renderContext)
        {
            if (string.IsNullOrEmpty(svg) || bounds == null) return svg;
            var level = RuntimeFeatureState.GetLevel();
            if (level == RuntimeFeatureLevel.Full) return svg;

            var ix = svg.LastIndexOf("</svg>", StringComparison.Ordinal);
            if (ix < 0) return svg;

            var available = bounds.Width - 2 * Margin;
            if (available <= 0) return svg;

            var text = GetCaption(level == RuntimeFeatureLevel.Trial);
            var textWidth = Measure(renderContext, text) ?? text.Length * FontSize * 0.5;
            double size = FontSize;
            if (textWidth > available)
            {
                //A narrow drawing gets a smaller text, so the caption is never cut.
                size *= available / textWidth;
                textWidth = available;
            }
            var x = Margin;
            var y = bounds.Height - Margin - size * 0.25;   //Baseline, above the descenders

            var element = $"<text xml:space=\"preserve\" x=\"{ToPixels(x)}\" y=\"{ToPixels(y)}\" " +
                          $"font-family=\"{FontFamilyAttribute}\" font-size=\"{ToPixels(size)}px\" fill=\"{TextColor}\" " +
                          $"textLength=\"{ToPixels(textWidth)}\" lengthAdjust=\"spacingAndGlyphs\">{text}</text>";
            return svg.Insert(ix, element);
        }

        /// <summary>
        /// The width of the caption in points at <see cref="FontSize"/>, or null if it cannot be measured.
        /// </summary>
        private static double? Measure(RenderContext renderContext, string text)
        {
            if (renderContext == null) return null;
            try
            {
                var family = renderContext.GetFamilyForTarget(FontFamily);
                var shaper = renderContext.FontEngine.GetMeasurementShaper(family, FontSubFamily.Regular);
                if (shaper == null) return null;
                return (double)shaper.ShapeLight(text).GetWidthInPoints(FontSize);
            }
            catch
            {
                //The caption is still written, with an estimated width.
                return null;
            }
        }

        private static string ToPixels(double points)
        {
            return Math.Round(points / 72D * 96D, 3).ToString("0.###", CultureInfo.InvariantCulture);
        }

        private static string GetCaption(bool trial)
        {
            byte[] d = trial ?
            new byte[]
            {
                0x1E, 0x1C, 0x1A, 0xF1, 0xD5, 0xD7, 0xA7, 0xF4, 0x92, 0x9F, 0x73, 0x70,
                0x09, 0x7F, 0x1B, 0x0C, 0x01, 0x0B, 0xFC, 0x80, 0xC4, 0xAC, 0xB7, 0x81,
                0x87, 0x26, 0x76, 0x08, 0x4D, 0x38, 0x32, 0x0D, 0x11, 0xAE, 0xF3, 0xD9,
                0xA2, 0xB7, 0x8D, 0x87, 0x60, 0x38, 0x07, 0x68, 0x3C, 0x28, 0x08, 0x14,
                0xEC, 0xED, 0xCA, 0xE0, 0xB0, 0xC2, 0x90, 0x6B, 0x78, 0x4B, 0x52, 0x3A,
                0x3A, 0x03, 0x1A, 0xE0, 0xBD, 0xC2, 0xD6, 0xB3, 0x84, 0x9C, 0x70, 0x71,
                0x05, 0x57, 0x33, 0x78, 0x0C, 0x0A, 0xFB, 0xF0, 0xD8, 0xCD, 0xBC, 0x8F,
                0x97, 0x76, 0x64, 0x45, 0x47, 0x23, 0x79, 0x0B, 0x16, 0xE7, 0xBB, 0xD8,
                0xD2, 0xEE, 0xAD, 0x95, 0x6C, 0x7D, 0x55, 0x51, 0x65, 0x22, 0x0F, 0x11,
                0xFA, 0xBA, 0xC5, 0xD3, 0xB9, 0xB7, 0x8C, 0x65, 0x3F,
            } :
            new byte[]
            {
                0x1E, 0x1C, 0x1A, 0xF1, 0xD5, 0xD7, 0xA7, 0xF4, 0x92, 0x9F, 0x73, 0x70,
                0x09, 0x7F, 0x1B, 0x0C, 0x01, 0x0B, 0xFC, 0x80, 0xC4, 0xAC, 0xB7, 0x81,
                0x87, 0x26, 0x76, 0x08, 0x57, 0x25, 0x35, 0x41, 0x1E, 0xE1, 0xF2, 0xDD,
                0xA4, 0xA0, 0x80, 0x9D, 0x64, 0x7A, 0x07, 0x54, 0x20, 0x39, 0x0E, 0x12,
                0xFE, 0xFB, 0x81, 0xE0, 0x81, 0x97, 0x81, 0x67, 0x7D, 0x47, 0x44, 0x2D,
                0x79, 0x0B, 0x5B, 0xEF, 0xF2, 0xC3, 0xD2, 0xB5, 0x93, 0x91, 0x6A, 0x75,
                0x49, 0x16, 0x2B, 0x31, 0x0A, 0x1F, 0xE5, 0xEF, 0xC8, 0x9E, 0xAE, 0x94,
                0xD1, 0x67, 0x63, 0x54, 0x59, 0x33, 0x24, 0x1B, 0x16, 0xEC, 0xEF, 0xDB,
                0xDC, 0xBC, 0xBA, 0xDE, 0x62, 0x7D, 0x4E, 0x14, 0x31, 0x39, 0x47, 0x0A,
                0xEC, 0xF7, 0xC4, 0xCA, 0xA8, 0xFE, 0x9B, 0x68, 0x78, 0x51, 0x13, 0x2A,
                0x3A, 0x12, 0x1E, 0xEB, 0xFC, 0x84,
            };
            const int a = 0x5D, m = 17;
            var buf = new char[d.Length];
            for (int i = 0; i < d.Length; i++)
                buf[i] = (char)(d[i] ^ ((a + i * m) & 0xFF));
            return new string(buf);
        }
    }
}
