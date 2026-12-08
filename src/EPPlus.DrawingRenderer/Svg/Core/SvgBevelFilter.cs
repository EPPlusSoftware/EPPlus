/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  08/12/2026         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.Fonts.OpenType.Utils;
using System;
using System.Globalization;
using System.Text;

namespace EPPlus.DrawingRenderer.Svg.Core
{
    /// <summary>
    /// Creates svg filter primitives that shade a shape with a top bevel, for any shape.
    /// The filter only uses the alpha of the shape, so it works for rectangles, pie slices, preset and custom shapes alike.
    /// 
    /// 1. Distance from the edge: the average of erosions of the shape at evenly spaced radii up to the bevel width, lightly blurred. 
    ///    Narrow shapes erode away before the bevel width, which gives a ridge as in Excel.
    /// 2. Height: a table maps the distance to the height of the bevel profile. A second table gives 1/sqrt(1 + slope^2) to normalize the normals.
    /// 3. Lighting: for each light, the height is sampled on both sides of each pixel along the light direction (feOffset), 
    ///    giving the slope towards the light. This is summed and clamped per light, normalized and multiplied with the source graphic, 
    ///    and a highlight is added where the surface is brighter than the flat face.
    ///    
    /// All values are carried in the alpha channel, as feComposite arithmetic is applied to all channels.
    /// All primitive values are in user units (primitiveUnits userSpaceOnUse), so the result is independent of the zoom level.
    /// The lighting primitives (feDiffuseLighting etc.) are not used, as they work in device pixels unless kernelUnitLength is supported.
    /// </summary>
    internal static class SvgBevelFilter
    {
        const int ErosionSteps = 6;
        const int TableSamples = 48;
        /// <summary>
        /// Scale of the lighting values, to keep them in the 0-1 range of the alpha channel.
        /// </summary>
        const double Scale = 0.5;

        /// <summary>
        /// Gets the filter primitives (without the filter element) for a top bevel.
        /// The last primitive has the result <paramref name="resultName"/> and is the source graphic shaded by the bevel.
        /// </summary>
        /// <param name="bevel">The bevel. Width and height in points.</param>
        /// <param name="rig">The lights</param>
        /// <param name="resultName">The result name of the last primitive</param>
        /// <returns>The primitives</returns>
        internal static string GetPrimitives(RenderBevelEffect bevel, BevelLightRig rig, string resultName)
        {
            var w = bevel.Width.PointToPixel();
            var h = bevel.Height.PointToPixel();
            var sb = new StringBuilder();
            if (w <= 0)
            {
                sb.Append($"<feOffset in=\"SourceGraphic\" dx=\"0\" dy=\"0\" result=\"{resultName}\"/>");
                return sb.ToString();
            }
            const string cif = "color-interpolation-filters=\"sRGB\"";

            //1. Distance from the edge in the alpha channel, 0 at the edge to 1 at the bevel width.
            string acc = null;
            for (int k = 1; k <= ErosionSteps; k++)
            {
                var r = (k - 0.5) * w / ErosionSteps;
                sb.Append($"<feMorphology in=\"SourceAlpha\" operator=\"erode\" radius=\"{F(r)}\" result=\"bvE{k}\"/>");
                if (acc == null)
                {
                    sb.Append($"<feComponentTransfer in=\"bvE{k}\" result=\"bvA{k}\" {cif}><feFuncA type=\"linear\" slope=\"{F(1D / ErosionSteps)}\"/></feComponentTransfer>");
                }
                else
                {
                    sb.Append($"<feComposite in=\"{acc}\" in2=\"bvE{k}\" operator=\"arithmetic\" k1=\"0\" k2=\"1\" k3=\"{F(1D / ErosionSteps)}\" k4=\"0\" result=\"bvA{k}\" {cif}/>");
                }
                acc = $"bvA{k}";
            }
            sb.Append($"<feGaussianBlur in=\"{acc}\" stdDeviation=\"{F(0.5 * w / ErosionSteps)}\" result=\"bvDb\" {cif}/>");
            sb.Append($"<feComposite in=\"bvDb\" in2=\"SourceAlpha\" operator=\"in\" result=\"bvD\" {cif}/>");

            //2. Height and normalization tables.
            var heights = new StringBuilder();
            var norms = new StringBuilder();
            for (int i = 0; i <= TableSamples; i++)
            {
                var u = (double)i / TableSamples;
                var s = u < 1 ? BevelProfile.GetSlope(bevel.BevelType, u) * h / w : 0;
                if (i > 0) { heights.Append(' '); norms.Append(' '); }
                heights.Append(F(BevelProfile.GetHeight(bevel.BevelType, u)));
                norms.Append(F(1 / Math.Sqrt(1 + s * s)));
            }
            sb.Append($"<feComponentTransfer in=\"bvD\" result=\"bvZ\" {cif}><feFuncA type=\"table\" tableValues=\"{heights}\"/></feComponentTransfer>");
            sb.Append($"<feComponentTransfer in=\"bvD\" result=\"bvN\" {cif}><feFuncA type=\"table\" tableValues=\"{norms}\"/></feComponentTransfer>");

            //3. Lighting. T = Scale * Weight * (Lz - dz/dl * |Lxy|), clamped to 0 by the alpha channel.
            var d = w / 6;
            string sum = null;
            for (int i = 0; i < rig.Lights.Length; i++)
            {
                var l = rig.Lights[i];
                var lxy = Math.Sqrt(l.X * l.X + l.Y * l.Y);
                double ux = 0, uy = 0;
                if (lxy > 0)
                {
                    ux = l.X / lxy;
                    uy = l.Y / lxy;
                }
                //The height at p + d*u and p - d*u. feOffset moves the image, so the offsets are negated.
                sb.Append($"<feOffset in=\"bvZ\" dx=\"{F(-d * ux)}\" dy=\"{F(-d * uy)}\" result=\"bvP{i}\"/>");
                sb.Append($"<feOffset in=\"bvZ\" dx=\"{F(d * ux)}\" dy=\"{F(d * uy)}\" result=\"bvM{i}\"/>");
                var k = Scale * lxy * h / (2 * d) * l.Weight;
                sb.Append($"<feComposite in=\"bvP{i}\" in2=\"bvM{i}\" operator=\"arithmetic\" k1=\"0\" k2=\"{F(-k)}\" k3=\"{F(k)}\" k4=\"{F(Scale * l.Z * l.Weight)}\" result=\"bvT{i}\" {cif}/>");
                if (sum == null)
                {
                    sum = $"bvT{i}";
                }
                else
                {
                    sb.Append($"<feComposite in=\"{sum}\" in2=\"bvT{i}\" operator=\"arithmetic\" k1=\"0\" k2=\"1\" k3=\"1\" k4=\"0\" result=\"bvS{i}\" {cif}/>");
                    sum = $"bvS{i}";
                }
            }
            sb.Append($"<feComposite in=\"{sum}\" in2=\"bvN\" operator=\"arithmetic\" k1=\"1\" k2=\"0\" k3=\"0\" k4=\"0\" result=\"bvL\" {cif}/>");

            //Brightness relative to the flat face: B = (Ambient + (1 - Ambient) * L / Scale) / Flat.
            var flat = rig.FlatBrightness;
            var slope = (1 - rig.Ambient) / Scale / flat;
            var intercept = rig.Ambient / flat;
            //Darkening, min(B, 1), as a gray image.
            sb.Append($"<feComponentTransfer in=\"bvL\" result=\"bvMa\" {cif}><feFuncA type=\"linear\" slope=\"{F(slope)}\" intercept=\"{F(intercept)}\"/></feComponentTransfer>");
            sb.Append($"<feColorMatrix in=\"bvMa\" type=\"matrix\" values=\"0 0 0 1 0  0 0 0 1 0  0 0 0 1 0  0 0 0 0 1\" result=\"bvMul\" {cif}/>");
            //Highlight, (B - 1) scaled so that the brightest possible surface gives HighlightGain, as a gray image.
            var hlScale = flat < 1 ? rig.HighlightGain / (1 / flat - 1) : 0;
            sb.Append($"<feComponentTransfer in=\"bvL\" result=\"bvHa\" {cif}><feFuncA type=\"linear\" slope=\"{F(slope * hlScale)}\" intercept=\"{F((intercept - 1) * hlScale)}\"/></feComponentTransfer>");
            sb.Append($"<feColorMatrix in=\"bvHa\" type=\"matrix\" values=\"0 0 0 1 0  0 0 0 1 0  0 0 0 1 0  0 0 0 0 1\" result=\"bvHl\" {cif}/>");

            //Shade the source graphic, add the highlight (screen) and clip to the shape.
            sb.Append($"<feComposite in=\"SourceGraphic\" in2=\"bvMul\" operator=\"arithmetic\" k1=\"1\" k2=\"0\" k3=\"0\" k4=\"0\" result=\"bvLit\" {cif}/>");
            sb.Append($"<feComposite in=\"bvLit\" in2=\"bvHl\" operator=\"arithmetic\" k1=\"-1\" k2=\"1\" k3=\"1\" k4=\"0\" result=\"bvLh\" {cif}/>");
            sb.Append($"<feComposite in=\"bvLh\" in2=\"SourceAlpha\" operator=\"in\" result=\"{resultName}\" {cif}/>");
            return sb.ToString();
        }

        private static string F(double v)
        {
            return v.ToString("0.####", CultureInfo.InvariantCulture);
        }
    }
}