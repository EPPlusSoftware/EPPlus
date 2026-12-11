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
    /// The filter only uses the alpha of the shape for the geometry, so it works for rectangles, pie slices, preset and custom shapes alike.
    ///
    /// 1. Distance from the edge: the average of erosions of the shape at evenly spaced radii up to the bevel width, lightly blurred.
    ///    Narrow shapes erode away before the bevel width, which gives a ridge as in Excel.
    ///    The square erosion is too slow on diagonal edges, so the max with an isotropic distance from a blurred copy of the shape is used.
    /// 2. Height: a table maps the distance to the height of the bevel profile. A second table gives 1/sqrt(1 + slope^2) to normalize the normals.
    /// 3. Lighting: for each light and highlight, the height is sampled on both sides of each pixel along the light direction (feOffset),
    ///    which gives n . L. The diffuse lights are summed to a color that multiplies the fill, the highlights are summed to a color that is added.
    ///    Excel's model: fill * (ambient + sum(light * max(0, n . L))) + sum(highlight * max(0, n . H)^exponent).
    /// 4. The lighting is applied to an opaque copy of the source graphic and the result is clipped with the source alpha,
    ///    so semi transparent fills keep their alpha.
    ///
    /// The geometry values are carried in the alpha channel, as feComposite arithmetic is applied to all channels.
    /// All primitive values are in user units (primitiveUnits userSpaceOnUse), so the result is independent of the zoom level.
    /// The lighting primitives (feDiffuseLighting etc.) are not used, as they work in device pixels unless kernelUnitLength is supported.
    /// </summary>
    internal static class SvgBevelFilter
    {
        const int TableSamples = 48;
        const int HighlightSamples = 32;
        const int IsotropicSamples = 160;
        /// <summary>
        /// The standard deviation of the blur for the isotropic distance field, relative to the bevel width. The bevel width is then at 1.43 sigma, where the blur still has a good resolution in 8 bits.
        /// </summary>
        const double IsotropicSigma = 0.7;
        /// <summary>
        /// Scale of n . L for the diffuse lights, to keep the unnormalized values in the 0-1 range of the alpha channel.
        /// </summary>
        const double DiffuseScale = 0.5;
        const string Cif = "color-interpolation-filters=\"sRGB\"";

        /// <summary>
        /// Gets the filter primitives (without the filter element) for a top bevel.
        /// The last primitive has the result <paramref name="resultName"/> and is the source graphic shaded by the bevel.
        /// </summary>
        /// <param name="bevel">The bevel. Width and height in points.</param>
        /// <param name="rig">The lights, rotated to the light direction</param>
        /// <param name="resultName">The result name of the last primitive</param>
        /// <returns>The primitives</returns>
        internal static string GetPrimitives(RenderBevelEffect bevel, BevelLightRig rig, string resultName)
        {
            var w = bevel.Width.PointToPixel();
            var h = bevel.Height.PointToPixel();
            var sb = new StringBuilder();
            if (w <= 0)
            {
                //No bevel, but a 3D shape still has a lit face. fill * diffuse + highlight on the unpremultiplied color, which keeps the alpha.
                sb.Append($"<feColorMatrix in=\"SourceGraphic\" type=\"matrix\" values=\"{F(rig.GetFaceDiffuse(0))} 0 0 0 {F(rig.GetFaceHighlight(0))}  0 {F(rig.GetFaceDiffuse(1))} 0 0 {F(rig.GetFaceHighlight(1))}  0 0 {F(rig.GetFaceDiffuse(2))} 0 {F(rig.GetFaceHighlight(2))}  0 0 0 1 0\" result=\"{resultName}\" {Cif}/>");
                return sb.ToString();
            }
            var steps = BevelProfile.GetResolution(bevel.BevelType);

            //1. Distance from the edge in the alpha channel, 0 at the edge to 1 at the bevel width.
            string acc = null;
            for (int k = 1; k <= steps; k++)
            {
                var r = (k - 0.5) * w / steps;
                sb.Append($"<feMorphology in=\"SourceAlpha\" operator=\"erode\" radius=\"{F(r)}\" result=\"bvE{k}\"/>");
                if (acc == null)
                {
                    sb.Append($"<feComponentTransfer in=\"bvE{k}\" result=\"bvA{k}\" {Cif}><feFuncA type=\"linear\" slope=\"{F(1D / steps)}\"/></feComponentTransfer>");
                }
                else
                {
                    sb.Append($"<feComposite in=\"{acc}\" in2=\"bvE{k}\" operator=\"arithmetic\" k1=\"0\" k2=\"1\" k3=\"{F(1D / steps)}\" k4=\"0\" result=\"bvA{k}\" {Cif}/>");
                }
                acc = $"bvA{k}";
            }
            sb.Append($"<feGaussianBlur in=\"{acc}\" stdDeviation=\"{F(0.5 * w / steps)}\" result=\"bvDb\" {Cif}/>");

            //The square erosion gives too wide bevels on diagonal edges (by up to sqrt(2) at 45 degrees), but is exact at the corners of rectangles.
            //A second distance field from a blur is isotropic: a straight edge blurred with sigma gives Phi(x / sigma) at the distance x inside the edge,
            //so a table with the inverse gives the distance. It underestimates the distance at convex corners and in narrow parts.
            //Both fields are at or below the true distance, so the max of them is used.
            var isoSigma = IsotropicSigma * w;
            var iso = new StringBuilder();
            for (int i = 0; i < IsotropicSamples; i++)
            {
                var v = (double)i / (IsotropicSamples - 1);
                var u = v <= 0.5 ? 0 : (v >= 1 ? 1 : Math.Min(1, IsotropicSigma * InverseNormal(v)));
                if (i > 0) iso.Append(' ');
                iso.Append(F(u));
            }
            sb.Append($"<feGaussianBlur in=\"SourceAlpha\" stdDeviation=\"{F(isoSigma)}\" result=\"bvG\" {Cif}/>");
            sb.Append($"<feComponentTransfer in=\"bvG\" result=\"bvI\" {Cif}><feFuncA type=\"table\" tableValues=\"{iso}\"/></feComponentTransfer>");
            //Max of the two fields: as opaque gray images, where feBlend lighten is the max per channel.
            sb.Append($"<feColorMatrix in=\"bvDb\" type=\"matrix\" values=\"0 0 0 1 0  0 0 0 1 0  0 0 0 1 0  0 0 0 0 1\" result=\"bvDg\" {Cif}/>");
            sb.Append($"<feColorMatrix in=\"bvI\" type=\"matrix\" values=\"0 0 0 1 0  0 0 0 1 0  0 0 0 1 0  0 0 0 0 1\" result=\"bvIg\" {Cif}/>");
            sb.Append($"<feBlend in=\"bvDg\" in2=\"bvIg\" mode=\"lighten\" result=\"bvMx\" {Cif}/>");
            sb.Append($"<feColorMatrix in=\"bvMx\" type=\"matrix\" values=\"0 0 0 0 0  0 0 0 0 0  0 0 0 0 0  1 0 0 0 0\" result=\"bvMa\" {Cif}/>");
            sb.Append($"<feGaussianBlur in=\"bvMa\" stdDeviation=\"{F(0.25 * w / steps)}\" result=\"bvMb\" {Cif}/>");
            sb.Append($"<feComposite in=\"bvMb\" in2=\"SourceAlpha\" operator=\"in\" result=\"bvD\" {Cif}/>");

            //2. Height and normalization tables. The heights are scaled to 0-1, the range is applied to the slope.
            var z = new double[TableSamples + 1];
            double zMin = double.MaxValue, zMax = double.MinValue;
            var norms = new StringBuilder();
            for (int i = 0; i <= TableSamples; i++)
            {
                var u = (double)i / TableSamples;
                z[i] = BevelProfile.GetHeight(bevel.BevelType, u);
                zMin = Math.Min(zMin, z[i]);
                zMax = Math.Max(zMax, z[i]);
                var s = u < 1 ? BevelProfile.GetSlope(bevel.BevelType, u) * h / w : 0;
                if (i > 0) norms.Append(' ');
                norms.Append(F(1 / Math.Sqrt(1 + s * s)));
            }
            var range = zMax - zMin;
            if (range <= 0) range = 1;
            var heights = new StringBuilder();
            for (int i = 0; i <= TableSamples; i++)
            {
                if (i > 0) heights.Append(' ');
                heights.Append(F((z[i] - zMin) / range));
            }
            sb.Append($"<feComponentTransfer in=\"bvD\" result=\"bvZ\" {Cif}><feFuncA type=\"table\" tableValues=\"{heights}\"/></feComponentTransfer>");
            sb.Append($"<feComponentTransfer in=\"bvD\" result=\"bvN\" {Cif}><feFuncA type=\"table\" tableValues=\"{norms}\"/></feComponentTransfer>");

            var d = w / (2 * steps);
            var zPx = h * range;    //The height of the table range in pixels.

            //3a. Diffuse lights. Each light gives DiffuseScale * max(0, n . L) in alpha, converted to the light color / 2 in rgb, then summed.
            string diffuse = null;
            for (int i = 0; i < rig.Lights.Length; i++)
            {
                var l = rig.Lights[i];
                var nl = AppendDotProduct(sb, $"bvL{i}", l, DiffuseScale, d, zPx);
                var c = 0.5 / DiffuseScale;
                //The ambient light is added to the first light. The diffuse color is stored as half the multiplier, as it can be above 1.
                var ar = i == 0 ? rig.AmbientR / 2 : 0;
                var ag = i == 0 ? rig.AmbientG / 2 : 0;
                var ab = i == 0 ? rig.AmbientB / 2 : 0;
                sb.Append($"<feColorMatrix in=\"{nl}\" type=\"matrix\" values=\"0 0 0 {F(l.R * c)} {F(ar)}  0 0 0 {F(l.G * c)} {F(ag)}  0 0 0 {F(l.B * c)} {F(ab)}  0 0 0 0 1\" result=\"bvLc{i}\" {Cif}/>");
                diffuse = AppendSum(sb, diffuse, $"bvLc{i}", $"bvLs{i}");
            }

            //3b. Highlights. Each highlight gives y = (n . H - c) / (1 - c) in alpha, a table gives (n . H)^exponent, converted to the highlight color.
            string specular = null;
            for (int i = 0; i < rig.Highlights.Length; i++)
            {
                var hl = rig.Highlights[i];
                var max = Math.Max(hl.R, Math.Max(hl.G, hl.B));
                if (max < 0.004) continue;  //Less than a color step.
                //The unnormalized n . H is highest where n = H, sqrt(1 + s^2) = 1 / Hz. Scale it to just below 1 there.
                var scale = Math.Abs(hl.Z) > 0.05 ? Math.Min(1, 0.98 * Math.Abs(hl.Z)) : 0.98;
                //Values of n . H below cutOff gives less than half a color step, so the alpha channel is spent on the range above.
                var cutOff = Math.Max(0, Math.Min(0.95, Math.Pow(1 / (510 * max), 1 / hl.Exponent)));
                var t = AppendDotProduct(sb, $"bvH{i}", hl, scale, d, zPx, cutOff);
                var table = new StringBuilder();
                for (int j = 0; j <= HighlightSamples; j++)
                {
                    var nh = cutOff + (1 - cutOff) * j / HighlightSamples;
                    if (j > 0) table.Append(' ');
                    table.Append(F(Math.Pow(nh, hl.Exponent)));
                }
                sb.Append($"<feComponentTransfer in=\"{t}\" result=\"bvHp{i}\" {Cif}><feFuncA type=\"table\" tableValues=\"{table}\"/></feComponentTransfer>");
                sb.Append($"<feColorMatrix in=\"bvHp{i}\" type=\"matrix\" values=\"0 0 0 {F(hl.R)} 0  0 0 0 {F(hl.G)} 0  0 0 0 {F(hl.B)} 0  0 0 0 0 1\" result=\"bvHc{i}\" {Cif}/>");
                specular = AppendSum(sb, specular, $"bvHc{i}", $"bvHs{i}");
            }

            //4. Light an opaque copy of the source graphic, add the highlights and clip with the source alpha.
            sb.Append($"<feColorMatrix in=\"SourceGraphic\" type=\"matrix\" values=\"1 0 0 0 0  0 1 0 0 0  0 0 1 0 0  0 0 0 0 1\" result=\"bvSrc\" {Cif}/>");
            var lit = "bvSrc";
            if (diffuse != null)
            {
                sb.Append($"<feComposite in=\"bvSrc\" in2=\"{diffuse}\" operator=\"arithmetic\" k1=\"2\" k2=\"0\" k3=\"0\" k4=\"0\" result=\"bvLit\" {Cif}/>");
                lit = "bvLit";
            }
            if (specular != null)
            {
                sb.Append($"<feComposite in=\"{lit}\" in2=\"{specular}\" operator=\"arithmetic\" k1=\"0\" k2=\"1\" k3=\"1\" k4=\"0\" result=\"bvSpec\" {Cif}/>");
                lit = "bvSpec";
            }
            sb.Append($"<feComposite in=\"{lit}\" in2=\"SourceAlpha\" operator=\"in\" result=\"{resultName}\" {Cif}/>");
            return sb.ToString();
        }

        /// <summary>
        /// Appends primitives giving scale * max(0, n . V) in the alpha channel, or (n . V - cutOff) / (1 - cutOff) if <paramref name="cutOff"/> is set.
        /// </summary>
        private static string AppendDotProduct(StringBuilder sb, string name, BevelLight v, double scale, double d, double zPx, double? cutOff = null)
        {
            var lxy = Math.Sqrt(v.X * v.X + v.Y * v.Y);
            double ux = 0, uy = 0;
            if (lxy > 0)
            {
                ux = v.X / lxy;
                uy = v.Y / lxy;
            }
            //The height at p + d*u and p - d*u. feOffset moves the image, so the offsets are negated.
            sb.Append($"<feOffset in=\"bvZ\" dx=\"{F(-d * ux)}\" dy=\"{F(-d * uy)}\" result=\"{name}p\"/>");
            sb.Append($"<feOffset in=\"bvZ\" dx=\"{F(d * ux)}\" dy=\"{F(d * uy)}\" result=\"{name}m\"/>");
            //Unnormalized: scale * (Vz - dz/dl * |Vxy|)
            var k = scale * lxy * zPx / (2 * d);
            sb.Append($"<feComposite in=\"{name}p\" in2=\"{name}m\" operator=\"arithmetic\" k1=\"0\" k2=\"{F(-k)}\" k3=\"{F(k)}\" k4=\"{F(scale * v.Z)}\" result=\"{name}u\" {Cif}/>");
            //Normalized
            if (cutOff.HasValue)
            {
                var c = cutOff.Value;
                sb.Append($"<feComposite in=\"{name}u\" in2=\"bvN\" operator=\"arithmetic\" k1=\"{F(1 / (scale * (1 - c)))}\" k2=\"0\" k3=\"0\" k4=\"{F(-c / (1 - c))}\" result=\"{name}\" {Cif}/>");
            }
            else
            {
                sb.Append($"<feComposite in=\"{name}u\" in2=\"bvN\" operator=\"arithmetic\" k1=\"1\" k2=\"0\" k3=\"0\" k4=\"0\" result=\"{name}\" {Cif}/>");
            }
            return name;
        }

        private static string AppendSum(StringBuilder sb, string sum, string item, string resultName)
        {
            if (sum == null) return item;
            sb.Append($"<feComposite in=\"{sum}\" in2=\"{item}\" operator=\"arithmetic\" k1=\"0\" k2=\"1\" k3=\"1\" k4=\"0\" result=\"{resultName}\" {Cif}/>");
            return resultName;
        }

        /// <summary>
        /// The inverse of the standard normal cumulative distribution (Acklam's approximation, relative error below 1.2e-9).
        /// </summary>
        private static double InverseNormal(double p)
        {
            double[] a = { -3.969683028665376e+01, 2.209460984245205e+02, -2.759285104469687e+02, 1.383577518672690e+02, -3.066479806614716e+01, 2.506628277459239e+00 };
            double[] b = { -5.447609879822406e+01, 1.615858368580409e+02, -1.556989798598866e+02, 6.680131188771972e+01, -1.328068155288572e+01 };
            double[] c = { -7.784894002430293e-03, -3.223964580411365e-01, -2.400758277161838e+00, -2.549732539343734e+00, 4.374664141464968e+00, 2.938163982698783e+00 };
            double[] d = { 7.784695709041462e-03, 3.224671290700398e-01, 2.445134137142996e+00, 3.754408661907416e+00 };
            const double low = 0.02425, high = 1 - low;
            if (p < low)
            {
                var q = Math.Sqrt(-2 * Math.Log(p));
                return (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1);
            }
            if (p > high)
            {
                var q = Math.Sqrt(-2 * Math.Log(1 - p));
                return -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1);
            }
            var r = p - 0.5;
            var s = r * r;
            return (((((a[0] * s + a[1]) * s + a[2]) * s + a[3]) * s + a[4]) * s + a[5]) * r / (((((b[0] * s + b[1]) * s + b[2]) * s + b[3]) * s + b[4]) * s + 1);
        }

        private static string F(double v)
        {
            return v.ToString("0.####", CultureInfo.InvariantCulture);
        }
    }
}