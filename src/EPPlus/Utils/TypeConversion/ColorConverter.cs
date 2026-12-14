/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  11/15/2021         EPPlus Software AB       Html export
 *************************************************************************************************/
using EPPlus.DrawingRenderer;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Style.Coloring;
using OfficeOpenXml.Drawing.Theme;
using OfficeOpenXml.Style;
using System;
using System.Drawing;
using System.Linq;
using TC = OfficeOpenXml.Utils.TypeConversion;

namespace OfficeOpenXml.Utils.TypeConversion
{
    public class ColorConverter
    {
        public static Color GetSchemeColor(ExcelTheme theme, eSchemeColor sColor)
        {
            var cm = theme.ColorScheme.GetColorByEnum(sColor);
            return GetThemeColor(cm);
        }

        public static Color GetThemeColor(ExcelTheme theme, eThemeSchemeColor tc)
        {
            var cm = theme.ColorScheme.GetColorByEnum(tc);
            return GetThemeColor(cm);
        }
        public static Color GetThemeColor(ExcelTheme theme, ExcelDrawingColorManager cm)
        {
            if(cm!=null && cm.ColorType==eDrawingColorType.Scheme)
            {
                ExcelDrawingThemeColorManager newCm;
                if (cm.SchemeColor.Color == eSchemeColor.Style)
                {
                    //At this stage we have no style and must use
                    //Hardcoded fallback. For fills (on charts) this is bg1
                    //For shapes Accent1
                    newCm = theme.ColorScheme.GetColorByEnum(eThemeSchemeColor.Background1);
                }
                else
                {
                    newCm = theme.ColorScheme.GetColorByEnum(cm.SchemeColor.Color);
                }
                var nc = GetThemeColor(newCm);
                return ApplyTransforms(nc, cm.Transforms);
            }
            var c=GetThemeColor(cm);
            return ApplyTransforms(c, cm.Transforms);

        }

        public static Color GetThemeColor(ExcelTheme theme, ExcelDrawingColorManager cm, ExcelDrawingColorManager cmStyle)
        {
            if (cm != null && cm.ColorType == eDrawingColorType.Scheme)
            {
                ExcelDrawingThemeColorManager newCm;
                if(cm.SchemeColor.Color == eSchemeColor.Style)
                {
                   return GetThemeColor(theme, cmStyle);
                }
                else
                {
                    newCm = theme.ColorScheme.GetColorByEnum(cm.SchemeColor.Color);
                }
                var nc = GetThemeColor(newCm);
                return ApplyTransforms(nc, cm.Transforms);
            }
            else if(cm == null)
            {
                ExcelDrawingThemeColorManager newCm;

                if(cmStyle.ColorType != eDrawingColorType.None)
                {
                    if (cmStyle.ColorType == eDrawingColorType.Scheme)
                    {
                        return GetThemeColor(theme, cmStyle);
                    }
                    else
                    {
                        newCm = theme.ColorScheme.GetColorByEnum(cmStyle.SchemeColor.Color);
                    }
                    var nc = GetThemeColor(newCm);
                    return ApplyTransforms(nc, cm.Transforms);
                }
                return Color.Empty;
            }

            var c = GetThemeColor(cm);
            return ApplyTransforms(c, cm.Transforms);

        }

        internal static Color ApplyTransforms(Color c, ExcelColorTransformCollection transforms)
        {
            if (transforms == null || transforms.Count == 0) return c;

            foreach (var t in transforms)
            {
                var v = t.Value / 100;  //Percentages as a fraction. Angles (Hue, HueOff) are in degrees and use t.Value.
                switch (t.Type)
                {
                    case eColorTransformType.Shade:
                        c = ApplyTintDrawing(c, -(1 - v));
                        break;
                    case eColorTransformType.Tint:
                        c = ApplyTintDrawing(c, 1 - v);
                        break;

                    //Hue, saturation and luminance.
                    case eColorTransformType.Hue:
                        c = ApplyHsl(c, hue: t.Value);
                        break;
                    case eColorTransformType.HueMod:
                        c = ApplyHueMod(c, v);
                        break;
                    case eColorTransformType.HueOff:
                        c = ApplyHueMod(c, 1, t.Value);
                        break;
                    case eColorTransformType.Comp:
                        c = ApplyHueMod(c, 1, 180);   //The complement has the opposite hue.
                        break;
                    case eColorTransformType.Sat:
                        c = ApplyHsl(c, saturation: v);
                        break;
                    case eColorTransformType.SatMod:
                        c = ApplySatMod(c, v);
                        break;
                    case eColorTransformType.SatOff:
                        c = ApplySatMod(c, 1, v);
                        break;
                    case eColorTransformType.Lum:
                        c = ApplyHsl(c, luminance: v);
                        break;
                    case eColorTransformType.LumMod:
                        c = ApplyLumMod(c, v);
                        break;
                    case eColorTransformType.LumOff:
                        c = ApplyLumMod(c, 1, v);
                        break;

                    //Red, green and blue. Applied to linear RGB.
                    case eColorTransformType.Red:
                        c = ApplyLinearChannel(c, 0, v, 0, true);
                        break;
                    case eColorTransformType.RedMod:
                        c = ApplyLinearChannel(c, 0, v, 0);
                        break;
                    case eColorTransformType.RedOff:
                        c = ApplyLinearChannel(c, 0, 1, v);
                        break;
                    case eColorTransformType.Green:
                        c = ApplyLinearChannel(c, 1, v, 0, true);
                        break;
                    case eColorTransformType.GreenMod:
                        c = ApplyLinearChannel(c, 1, v, 0);
                        break;
                    case eColorTransformType.GreenOff:
                        c = ApplyLinearChannel(c, 1, 1, v);
                        break;
                    case eColorTransformType.Blue:
                        c = ApplyLinearChannel(c, 2, v, 0, true);
                        break;
                    case eColorTransformType.BlueMod:
                        c = ApplyLinearChannel(c, 2, v, 0);
                        break;
                    case eColorTransformType.BlueOff:
                        c = ApplyLinearChannel(c, 2, 1, v);
                        break;

                    //Boolean transforms.
                    case eColorTransformType.Inv:
                        c = ApplyInverse(c);
                        break;
                    case eColorTransformType.Gray:
                        c = ApplyGray(c);
                        break;
                    case eColorTransformType.Gamma:
                        c = ApplyGamma(c, 1 / 2.3);
                        break;
                    case eColorTransformType.InvGamma:
                        c = ApplyGamma(c, 2.3);
                        break;

                    //Alpha.
                    case eColorTransformType.Alpha:
                        c = Color.FromArgb(ToByte(v), c.R, c.G, c.B);
                        break;
                    case eColorTransformType.AlphaMod:
                        c = Color.FromArgb(ToByte(c.A / 255D * v), c.R, c.G, c.B);
                        break;
                    case eColorTransformType.AlphaOff:
                        c = Color.FromArgb(ToByte(c.A / 255D + v), c.R, c.G, c.B);
                        break;
                }
            }
            return c;
        }

        /// <summary>
        /// Modulates and offsets the hue. The hue is in degrees and wraps around.
        /// </summary>
        internal static Color ApplyHueMod(Color c, double hueMod = 1, double hueOff = 0)
        {
            ExcelDrawingRgbColor.GetHslColor(c, out double h, out double s, out double l);
            return FromHsl(c.A, h * hueMod + hueOff, s, l);
        }

        internal static Color ApplyLumMod(Color c, double lumMod = 1, double lumOff = 0)
        {
            ExcelDrawingRgbColor.GetHslColor(c, out double h, out double s, out double l);
            return FromHsl(c.A, h, s, l * lumMod + lumOff);
        }

        internal static Color ApplySatMod(Color c, double satMod = 1, double satOff = 0)
        {
            ExcelDrawingRgbColor.GetHslColor(c, out double h, out double s, out double l);
            return FromHsl(c.A, h, s * satMod + satOff, l);
        }

        /// <summary>
        /// Sets the absolute hue (degrees), saturation or luminance (0-1). Components that are null are kept.
        /// </summary>
        internal static Color ApplyHsl(Color c, double? hue = null, double? saturation = null, double? luminance = null)
        {
            ExcelDrawingRgbColor.GetHslColor(c, out double h, out double s, out double l);
            return FromHsl(c.A, hue ?? h, saturation ?? s, luminance ?? l);
        }

        /// <summary>
        /// Sets, modulates or offsets one channel in linear RGB, as DrawingML's red, green and blue transforms.
        /// </summary>
        /// <param name="c">The color</param>
        /// <param name="channel">0 red, 1 green, 2 blue</param>
        /// <param name="mod">The modulation, or the absolute value if <paramref name="absolute"/> is set</param>
        /// <param name="off">The offset</param>
        /// <param name="absolute">If the channel is set to <paramref name="mod"/></param>
        internal static Color ApplyLinearChannel(Color c, int channel, double mod, double off, bool absolute = false)
        {
            var rgb = new[] { ToLinear(c.R), ToLinear(c.G), ToLinear(c.B) };
            rgb[channel] = absolute ? mod : rgb[channel] * mod + off;
            return Color.FromArgb(c.A, ToSrgb(rgb[0]), ToSrgb(rgb[1]), ToSrgb(rgb[2]));
        }

        /// <summary>
        /// The inverse color, inverted in linear RGB.
        /// </summary>
        internal static Color ApplyInverse(Color c)
        {
            return Color.FromArgb(c.A, ToSrgb(1 - ToLinear(c.R)), ToSrgb(1 - ToLinear(c.G)), ToSrgb(1 - ToLinear(c.B)));
        }

        /// <summary>
        /// A gray scale color with the weights used by Office (22% red, 72% green, 6% blue).
        /// </summary>
        internal static Color ApplyGray(Color c)
        {
            var gray = ToByte((c.R * 0.22 + c.G * 0.72 + c.B * 0.06) / 255D);
            return Color.FromArgb(c.A, gray, gray, gray);
        }

        /// <summary>
        /// A gamma shift of the color in linear RGB. Gamma uses 1/2.3, which lightens the color. InvGamma uses 2.3, which darkens it.
        /// </summary>
        internal static Color ApplyGamma(Color c, double gamma)
        {
            return Color.FromArgb(c.A, ToSrgb(Math.Pow(ToLinear(c.R), gamma)), ToSrgb(Math.Pow(ToLinear(c.G), gamma)), ToSrgb(Math.Pow(ToLinear(c.B), gamma)));
        }

        /// <summary>
        /// Creates a color from hue (degrees, wrapped), saturation and luminance (0-1, clamped), keeping the alpha.
        /// </summary>
        private static Color FromHsl(int alpha, double h, double s, double l)
        {
            h %= 360;
            if (h < 0) h += 360;
            s = Math.Max(0, Math.Min(1, s));
            l = Math.Max(0, Math.Min(1, l));
            return Color.FromArgb(alpha, ExcelDrawingHslColor.GetRgb(h, s, l));
        }

        private static double ToLinear(byte v)
        {
            var c = v / 255D;
            return c <= 0.04045 ? c / 12.92 : Math.Pow((c + 0.055) / 1.055, 2.4);
        }

        private static byte ToSrgb(double c)
        {
            c = Math.Max(0, Math.Min(1, c));
            return ToByte(c <= 0.0031308 ? c * 12.92 : 1.055 * Math.Pow(c, 1 / 2.4) - 0.055);
        }

        private static byte ToByte(double v)
        {
            return (byte)Math.Round(Math.Max(0, Math.Min(1, v)) * 255);
        }        /// <summary>
                 /// Converts the color to a <see cref="Color"/>
                 /// </summary>
                 /// <param name="cm">The theme color manager</param>
                 /// <returns>The RGB color</returns>
        public static Color GetThemeColor(ExcelDrawingThemeColorManager cm)
        {
            Color color;
            switch (cm.ColorType)
            {
                case eDrawingColorType.Rgb:
                    color = cm.RgbColor.Color;
                    break;
                case eDrawingColorType.Preset:
                    color = Color.FromName(cm.PresetColor.Color.ToString());
                    break;
                case eDrawingColorType.System:
                    color = cm.SystemColor.GetColor();
                    break;
                case eDrawingColorType.RgbPercentage:
                    var rp = cm.RgbPercentageColor;
                    color = Color.FromArgb(GetRgpPercentToRgb(rp.RedPercentage),
                                           GetRgpPercentToRgb(rp.GreenPercentage),
                                           GetRgpPercentToRgb(rp.BluePercentage));
                    
                    break;
                case eDrawingColorType.Hsl:
                    color = cm.HslColor.GetRgbColor();
                    break;
                default:
                    color = Color.Empty;
                    break;
            }

            //TODO:Apply Transforms
            return color;
        }

        private static int GetRgpPercentToRgb(double percentage)
        {
            if (percentage < 0) return 0;
            if (percentage > 255) return 255;
            return (int)(percentage * 255 / 100);
        }
        internal static Color ApplyTint(Color ret, double tint)
        {
            if (tint == 0)
            {
                return ret;
            }
            else
            {
                ExcelDrawingRgbColor.GetHslColor(ret, out double h, out double s, out double l);
                if (tint < 0)
                {
                    l = l * (1.0 + tint);
                }
                else if (tint > 0)
                {
                    l += (1 - l) * tint;
                }
                return ExcelDrawingHslColor.GetRgb(h, s, l);
            }
            //if (tint < 0)
            //{
            //    double shade = 1+tint;
            //    var r = (byte)Math.Round(ret.R * shade);
            //    var g = (byte)Math.Round(ret.G * shade);
            //    var b = (byte)Math.Round(ret.B * shade); 
            //    return Color.FromArgb(ret.A, r, g, b);
            //}
            //else if(tint > 0)
            //{
            //    double blend = 1.0 - tint;
            //    var r = (byte)Math.Round(ret.R + (255 - ret.R) * blend);
            //    var g = (byte)Math.Round(ret.G + (255 - ret.G) * blend);
            //    var b = (byte)Math.Round(ret.B + (255 - ret.B) * blend);
            //    return Color.FromArgb(ret.A, r, g, b);
            //}
            //return ret;
        }

        internal static Color AlternativeTint(Color ret, double tint)
        {
            if (tint < 0)
            {
                double shade = 1d + tint;
                var r = (byte)Math.Round(ret.R * shade);
                var g = (byte)Math.Round(ret.G * shade);
                var b = (byte)Math.Round(ret.B * shade);
                return Color.FromArgb(ret.A, r, g, b);
            }
            else if (tint > 0)
            {
                double blend = 1.0d - tint;
                //Docs state 10% input means A 10% tint is 10% of the input color combined with 90% white
                //"20.1.2.3.34 tint (Tint)
                //This element specifies a lighter version of its input color. A 10 % tint is 10 % of the input color combined with
                //90 % white."

                var r = (byte)Math.Round(ret.R * tint + (254.3d * blend));
                var g = (byte)Math.Round(ret.G * tint + (254.3d * blend));
                var b = (byte)Math.Round(ret.B * tint + (254.3d * blend));
                return Color.FromArgb(ret.A, r, g, b);
            }
            return ret;
        }

        internal static Color ApplyTintDrawing_old(Color ret, double tint)
        {
            //if (tint == 0)
            //{
            //    return ret;
            //}
            //else
            //{
            //    ExcelDrawingRgbColor.GetHslColor(ret, out double h, out double s, out double l);
            //    if (tint < 0)
            //    {
            //        l = l * (1.0 + tint);
            //    }
            //    else if (tint > 0)
            //    {
            //        l += (1 - l) * tint;
            //    }
            //    return ExcelDrawingHslColor.GetRgb(h, s, l);
            //}
            if (tint < 0)
            {
                double shade = 1d + tint;
                var r = (byte)Math.Round(ret.R * shade);
                var g = (byte)Math.Round(ret.G * shade);
                var b = (byte)Math.Round(ret.B * shade);
                return Color.FromArgb(ret.A, r, g, b);
            }
            else if (tint > 0)
            {
                double blend = 1.0d - tint;
                var r = (byte)Math.Round(ret.R + (255d - ret.R) * blend);
                var g = (byte)Math.Round(ret.G + (255d - ret.G) * blend);
                var b = (byte)Math.Round(ret.B + (255d - ret.B) * blend);
                return Color.FromArgb(ret.A, r, g, b);
            }
            return ret;
        }
        internal static Color ApplyTintDrawing(Color color, double tint)
        {
            if (tint > 1) tint = 1;
            if (tint < -1) tint = -1;
            byte r = ApplyChannel(color.R, tint);
            byte g = ApplyChannel(color.G, tint);
            byte b = ApplyChannel(color.B, tint);

            return Color.FromArgb(color.A, r, g, b);
        }

        private static byte ApplyChannel(byte channel, double tint)
        {
            double linear = SrgbToLinear(channel / 255.0);

            double result = tint <= 0
                ? linear * (1.0 + tint)          // shade: toward black
                : linear * (1.0 - tint) + tint;  // tint:  toward white

            return (byte)Math.Round(LinearToSrgb(result) * 255.0d);
        }

        private static double SrgbToLinear(double c) =>
            c <= 0.04045 ? c / 12.92 : Math.Pow((c + 0.055) / 1.055, 2.4);

        private static double LinearToSrgb(double c) =>
            c <= 0.0031308 ? c * 12.92 : 1.055 * Math.Pow(c, 1.0 / 2.4) - 0.055;
        
        internal static Color ApplyBlend(Color color, Color blendColor, double percent)
        {
            var colorPercent = 1 - percent;
            var r = (int)Math.Min(255D, color.R * colorPercent + blendColor.R * percent);
            var g = (int)Math.Min(255D, color.G * colorPercent + blendColor.G * percent);
            var b = (int)Math.Min(255D, color.B * colorPercent + blendColor.B * percent);
            return Color.FromArgb(0xff, r, g, b);
        }
        internal static Color GetAdjustedColor(PathFillMode fillColorSource, Color fc)
        {
            switch (fillColorSource)
            {
                case PathFillMode.Darken:
                    fc = TC.ColorConverter.ApplyBlend(fc, Color.Black, 0.4);
                    break;
                case PathFillMode.DarkenLess:
                    fc = TC.ColorConverter.ApplyBlend(fc, Color.Black, 50D / 255D);
                    break;
                case PathFillMode.LightenLess:
                    fc = TC.ColorConverter.ApplyBlend(fc, Color.White, 50D / 255D);
                    break;
                case PathFillMode.Lighten:
                    fc = TC.ColorConverter.ApplyBlend(fc, Color.White, 0.4);
                    break;
            }

            return fc;
        }

        internal static double GetOpacity(ExcelDrawingColorManager color)
        {
            if(color.Transforms.Where(t=>t.Type==eColorTransformType.Alpha).FirstOrDefault() is IColorTransformItem alpha)
            {
                return alpha.Value / 100;
            }
            return 1D;
        }
    }
}
