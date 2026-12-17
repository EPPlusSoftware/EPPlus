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
using EPPlus.Export.Pdf.Helpers;
using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Chart.Style;
using OfficeOpenXml.Drawing.Renderer.RenderItems.Fill;
using OfficeOpenXml.Drawing.Style.Coloring;
using OfficeOpenXml.Drawing.Style.Effect;
using OfficeOpenXml.Drawing.Theme;
using OfficeOpenXml.Style;
using System;
using System.ComponentModel.DataAnnotations.Schema;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Security.Cryptography.Xml;
using tc = OfficeOpenXml.Utils.TypeConversion;
namespace EPPlusImageRenderer.RenderItems
{
    internal enum SvgFillType
    {
        SolidFill,
        GradientFill,
        PatternFill
    }
    internal static class DrawingRenderItemExtentions
    {
        internal static void SetDrawingPropertiesFill(this RenderItemStyle style, ExcelTheme theme, ExcelDrawingFill fill, ExcelDrawingColorManager color, UserSpaceSettings gradientUserSpace = UserSpaceSettings.ObjectBoundingBox, Color? nullColor = null)
        {
            switch (fill.Style)
            {

                case eFillStyle.PatternFill:
                    style.PatternFill = new DrawingRenderPatternFill(theme, fill.PatternFill, style.FillColorSource);
                    break;
                case eFillStyle.BlipFill:
                    style.BlipFill = new DrawingRenderBlipFill(fill.BlipFill);
                    break;
                default:
                    SetDrawingPropertiesFillBasic(style, theme, fill, color, gradientUserSpace, nullColor);
                    break;
            }
        }
        internal static void SetDrawingPropertiesFillBasic(this RenderItemStyle style, ExcelTheme theme, ExcelDrawingFillBasic fill, ExcelDrawingColorManager color, UserSpaceSettings gradientUserSpaceOnUse, Color? nullColor)
        {
            double opacity = double.NaN;
            var fillNew = GetFillNew(fill, theme, color, style.FillColorSource, out opacity, () => { return nullColor; }, out DrawingRenderGradientFill gradFill, gradientUserSpaceOnUse);

            if(gradFill != null)
            {
                //Special case for gradFIll as it does not return string
                style.GradientFill = gradFill;
                style.FillType = FillType.GradientFill;
                style.FillColor = null;
            }
            else
            {
                style.FillColor = fillNew;
            }

            if (!double.IsNaN(opacity))
            {
                style.FillOpacity = opacity;
            }
        }

        //bg1 is the hard-coded default of solid fill according to ooxml docs (MS-OE376)
        private static Color GetSchemeColor(ExcelTheme theme, eSchemeColor schemeColor = eSchemeColor.Background1)
        {
            var bg1 = theme.ColorScheme.GetColorByEnum(schemeColor);
            return tc.ColorConverter.GetThemeColor(bg1);
        }

        private static Color? GetFillColorFromTheme(ExcelTheme theme, Func<Color?> GetDefaultThemeColor)
        {
            Color? fc = GetDefaultThemeColor();

            if (fc.HasValue == false)
            {
                //Hardcoded default.
                //Bg1 or alternatively accent 1
                fc = theme.FormatScheme.BackgroundFillStyle[0].Color;
            }
            return fc;
        }

        private static Color? GetFillColorFromReference(ExcelDrawingColorManager styleFillColor, ExcelTheme theme, ExcelDrawingFillBasic fill)
        {
            if(styleFillColor != null)
            {
                Color? fc = tc.ColorConverter.GetThemeColor(theme, fill?.SolidFill?.Color, styleFillColor);
                return fc;
            }
            return null;
        }

        private static string GetFallbackFill(ExcelTheme theme, ExcelDrawingFillBasic itemFill, ExcelDrawingColorManager reference, PathFillMode colorSource, out double opacity, Func<Color?> GetDefaultThemeColor)
        {
            Color? fc = null;

            //We already know the fill has "NoFill"
            //NoFill has two cases. Either the node does not exist. Or it has been set to NoFill specifically
            if (itemFill == null || itemFill.IsEmpty)
            {
                //The node itself does not exist. It needs to check for potential fallbacks
                //Move on to 2. StyleManager
                //Actually it does not appear to check styleManager directly. Theme may check it or individual nodes but not as a fallback?
                //fc = GetFillColorFromReference(reference, theme, itemFill);

                if (fc.HasValue == false)
                {
                    
                    //Move on to 3. Theme
                    fc = GetFillColorFromTheme(theme, GetDefaultThemeColor);

                    if(fc.HasValue && fc.Value.ToArgb() == Color.Transparent.ToArgb())
                    {
                        opacity = 1d;
                        return "none";
                    }
                }
            }
            else
            {
                opacity = 1d;
                //The node has specifically been set to NoFill AKA Transparent
                return "none";
            }

            if (fc.HasValue == false)
            {
                throw new InvalidOperationException("Fallback color must exist");
            }

            return GetAdjustmentsAndTransparency(fc.Value, colorSource, out opacity);
        }


        private static string GetAdjustmentsAndTransparency(Color fc, PathFillMode colorSource, out double opacity)
        {
            fc = tc.ColorConverter.GetAdjustedColor(colorSource, fc);
            if (fc.A < 255 && fc != Color.Empty)
            {
                opacity = fc.A / 255D;
            }
            else
            {
                opacity = 1d;
            }
            return "#" + fc.ToArgb().ToString("x8").Substring(2);
        }

        internal static string GetFillNew(ExcelDrawingFillBasic fill, ExcelTheme theme, ExcelDrawingColorManager reference, PathFillMode fillMode, out double opacity,  Func<Color?> GetHardCodedDefaultForItem, out DrawingRenderGradientFill gradFill, UserSpaceSettings gradientUserSpaceOnUse = UserSpaceSettings.UserSpaceOnUse_Global)
        {
            string fillStr = string.Empty;
            gradFill = null;
            opacity = 1d;

            //The Fallback chain of styles for drawing objects is:
            //1. Chart.Border (make sure to note the chart style ID
            //2. Chart.StyleManager.ChartArea.BorderReference
            //3. Theme.FormatScheme.BorderStyle[0] for subtle, [1] Moderate [2] Intense
            //4. If none of these contain even an empty node for the relevant property, Fallback to hardcoded documentation defaults 

            if(fill == null)
            {
                fillStr = GetFallbackFill(theme, fill, reference, fillMode, out opacity, GetHardCodedDefaultForItem);
            }
            else
            {
                switch (fill.Style)
                {
                    case eFillStyle.NoFill:
                        //Either transparent or Fallback to style hierarhy (options 2, 3 or 4)
                         fillStr = GetFallbackFill(theme, fill, reference, fillMode, out opacity, GetHardCodedDefaultForItem);
                        break;
                    case eFillStyle.SolidFill:
                        //1. Standard case. There is a fill color to apply.
                        //Send in styleFill as well since a solid fill can refer to style color
                        var fc = tc.ColorConverter.GetThemeColor(theme, fill.SolidFill.Color, reference);
                        fillStr = GetAdjustmentsAndTransparency(fc, fillMode, out opacity);
                        break;
                    case eFillStyle.GradientFill:
                        gradFill = new DrawingRenderGradientFill(theme, fill.GradientFill, gradientUserSpaceOnUse);
                        break;
                }

            }
            return fillStr;
        }

        internal static void SetDrawingPropertiesBorder(this RenderItemStyle style, ExcelTheme theme, ExcelDrawingBorder border, ExcelChartStyleColorManager reference, bool hasBorder, Func<Color?> GetStyleDefaultColor, double defaultWidth = 1.5d, UserSpaceSettings gradientUserSpaceOnUse = UserSpaceSettings.UserSpaceOnUse_Global)
        {
            string fillColorStr = null;
            DrawingRenderGradientFill gradFill = null;
            double opacity = 1d;

            if (border == null || border.IsEmpty)
            {
                if (hasBorder)
                {
                    fillColorStr = GetFillNew(null, theme, reference, style.BorderColorSource, out opacity, GetStyleDefaultColor, out gradFill);
                }
            }
            else
            {
                fillColorStr = GetFillNew(border.Fill, theme, reference, style.BorderColorSource, out opacity, GetStyleDefaultColor, out gradFill);
            }

            if(gradFill != null)
            {
                //Special case as gradfill does not return a string
                style.BorderGradientFill = new DrawingRenderGradientFill(theme, border.Fill.GradientFill, gradientUserSpaceOnUse);
                style.BorderColor = null;
            }
            else
            {
                style.BorderColor = fillColorStr;
                style.BorderGradientFill = null;
            }

            style.BorderOpacity = opacity;

            if (style.BorderColorSource != PathFillMode.None)
            {
                style.BorderWidth = (border?.Width ?? 0D) == 0D ? defaultWidth : border.Width;
                if (border != null && border.LineStyle.HasValue && border.LineStyle != eLineStyle.Solid)
                {
                    style.BorderDashArray = GetDashArray(border, style.BorderWidth.Value);
                }
                if (border != null && border.CompoundLineStyle != eCompoundLineStyle.Single)
                {
                    style.CompoundLineStyle = (CompoundLineStyle)border.CompoundLineStyle;
                    //TODO:Add support double compound borders.
                }
                //The cap attribute on a:ln, for example cap="rnd" on a line series. A missing attribute is flat, so the style's default is kept.
                if (border != null && border.IsEmpty == false && border.LineCap != eLineCap.Flat)
                {
                    style.LineCap = border.LineCap == eLineCap.Round ? LineCap.Round : LineCap.Square;
                }
            }
        }

        //internal static void SetDrawingPropertiesBorder(this RenderItem item, ExcelTheme theme, ExcelDrawingBorder border, ExcelChartStyleColorManager color, bool hasBorder, Color? nullColor=null, double defaultWidth = 1.5, UserSpaceSettings gradientUserSpaceOnUse = UserSpaceSettings.UserSpaceOnUse_Global, eChartStyle styleId = eChartStyle.Style2)
        //{
        //    double? opacity = null;
        //    //GetFillColor(theme, null, color, item.BorderColorSource, out opacity, nullColor ?? theme.ColorScheme.Dark1.GetColor(), styleId);
        //    opacity = double.NaN;
        //    SetDrawingPropertiesBorder(item, theme, color, border, opacity.Value, hasBorder, () => { return nullColor; }, gradientUserSpaceOnUse);
        //    //if (border == null)
        //    //{
        //    //    if (hasBorder)
        //    //    {
        //    //        item.BorderColor = GetFillColor(theme, null, color, item.BorderColorSource, out opacity, nullColor ?? theme.ColorScheme.Dark1.GetColor());
        //    //    }
        //    //}
        //    //else
        //    //{
        //    //    switch (border.Fill.Style)
        //    //    {
        //    //        case eFillStyle.NoFill:
        //    //            if (border.Fill.IsEmpty)
        //    //            { 
        //    //                item.BorderColor = GetFillColor(theme, border.Fill, color, item.BorderColorSource, out opacity, nullColor ?? theme.ColorScheme.Dark1.GetColor());
        //    //            }
        //    //            else
        //    //            {
        //    //                item.BorderColor = "none";
        //    //            }
        //    //            break;
        //    //        case eFillStyle.SolidFill:
        //    //            item.BorderColor = GetFillColor(theme, border.Fill, color, item.BorderColorSource, out opacity);
        //    //            item.BorderGradientFill = null;
        //    //            break;
        //    //        case eFillStyle.GradientFill:
        //    //            item.BorderGradientFill = new DrawingRenderGradientFill(theme, border.Fill.GradientFill, gradientUserSpaceOnUse);
        //    //            item.BorderColor = null;
        //    //            break;
        //    //    }
        //    //}

        //    //if (opacity != double.NaN)
        //    //{
        //    //    item.BorderOpacity = opacity;
        //    //}

        //    //if (hasBorder && item.BorderColorSource != PathFillMode.None)
        //    //{
        //    //    item.BorderWidth = (border?.Width??0D) == 0D ? defaultWidth : border.Width;
        //    //    if (border!=null && border.LineStyle.HasValue && border.LineStyle != eLineStyle.Solid)
        //    //    {
        //    //        item.BorderDashArray = GetDashArray(border, item.BorderWidth.Value);
        //    //    }
        //    //    if (border != null && border.CompoundLineStyle != eCompoundLineStyle.Single)
        //    //    {
        //    //        item.CompoundLineStyle = (CompoundLineStyle)border.CompoundLineStyle;
        //    //        //TODO:Add support double compound borders.
        //    //    }
        //    //}
        //}
        internal static void SetDrawingPropertiesEffects(this RenderItemStyle style, ExcelTheme theme, ExcelDrawingEffectStyle effect)
        {
            if (effect.HasGlow)
            {
                style.GlowRadius = effect.Glow.Radius;
                var gc = GetEffectColor(theme, effect.Glow.Color);
                if(gc.A>0)
                {
                    style.GlowOpacity = Math.Round(gc.A / 255D * 100); 
                }
                style.GlowColor = "#" + gc.ToArgb().ToString("x8").Substring(2);
            }
            if (effect.HasOuterShadow)
            {
                style.OuterShadowEffect = new RenderShadowEffect();
                style.OuterShadowEffect.OuterShadowEffectColor = GetEffectColor(theme, effect.OuterShadow.Color);
                style.OuterShadowEffect.Direction = effect.OuterShadow.Direction;
                style.OuterShadowEffect.BlurRadius = effect.OuterShadow.BlurRadius;
                style.OuterShadowEffect.Distance = effect.OuterShadow.Distance;
                SetShadowTransform(style.OuterShadowEffect, effect.OuterShadow);
            }
            if (effect.HasInnerShadow)
            {
                style.InnerShadowEffect = new RenderShadowEffect();
                style.InnerShadowEffect.OuterShadowEffectColor = GetEffectColor(theme, effect.InnerShadow.Color);
                style.InnerShadowEffect.Direction = effect.InnerShadow.Direction;
                style.InnerShadowEffect.BlurRadius = effect.InnerShadow.BlurRadius;
                style.InnerShadowEffect.Distance = effect.InnerShadow.Distance;
            }
        }
        /// <summary>
        /// Sets the scale, skew and alignment of a shadow. Excel uses these for the perspective shadows.
        /// </summary>
        internal static void SetShadowTransform(RenderShadowEffect shadow, ExcelDrawingOuterShadowEffect outerShadow)
        {
            shadow.ScaleX = outerShadow.HorizontalScalingFactor / 100D;
            shadow.ScaleY = outerShadow.VerticalScalingFactor / 100D;
            shadow.SkewX = outerShadow.HorizontalSkewAngle;
            shadow.SkewY = outerShadow.VerticalSkewAngle;
            var alignment = outerShadow.Alignment.ToString();
            shadow.AlignX = alignment.Contains("Left") ? 0D : (alignment.Contains("Right") ? 1D : 0.5D);
            shadow.AlignY = alignment.StartsWith("Top") ? 0D : (alignment.StartsWith("Bottom") ? 1D : 0.5D);
        }

        /// <summary>
        /// The color of a glow or shadow effect set directly on the drawing (not through a chart style or theme reference).
        /// A placeholder color (phClr) there has nothing to take its color from, and Excel draws it black.
        /// Other colors are resolved from the theme.
        /// </summary>
        private static Color GetEffectColor(ExcelTheme theme, ExcelDrawingColorManager color)
        {
            if (color != null && color.ColorType == eDrawingColorType.Scheme && color.SchemeColor.Color == eSchemeColor.Style)
            {
                return tc.ColorConverter.ApplyTransforms(Color.Black, color.Transforms);
            }
            return tc.ColorConverter.GetThemeColor(theme, color);
        }

        private static double[] GetDashArray(ExcelDrawingBorder border, double width)
        {
            var lw = (int)Math.Round(width * ExcelDrawing.EMU_PER_POINT / ExcelDrawing.EMU_PER_PIXEL);
            switch (border.LineStyle)
            {
                case eLineStyle.Dot:
                    return new double[] { lw, 4 * lw };
                case eLineStyle.DashDot:
                    return new double[] { 4 * lw, 3 * lw, lw, 3 * lw };
                case eLineStyle.Dash:
                    return new double[] { 4 * lw, 3 * lw };
                case eLineStyle.LongDash:
                    return new double[] { 8 * lw, 3 * lw };
                case eLineStyle.LongDashDot:
                    return new double[] { 8 * lw, 3 * lw, lw, 3 * lw };
                case eLineStyle.LongDashDotDot:
                    return new double[] { 8 * lw, 3 * lw, lw, 3 * lw, lw, 3 * lw };
                case eLineStyle.SystemDash:
                    return new double[] { 3 * lw, lw };
                case eLineStyle.SystemDot:
                    return new double[] { lw, lw };
                case eLineStyle.SystemDashDot:
                    return new double[] { 3 * lw, lw, lw, lw };
                case eLineStyle.SystemDashDotDot:
                    return new double[] { 3 * lw, lw, lw, lw, lw, lw };
            }
            return null;
        }

        private static string GetFillColor(ExcelTheme theme, ExcelDrawingFillBasic fill, ExcelDrawingColorManager styleFillColor, PathFillMode fillColorSource, out double? opacity,  Color? nullColor = null, eChartStyle chartStyle = eChartStyle.Style2)
        {
            opacity = null;
            if (fillColorSource == PathFillMode.None)
            {
                return "none";
            }

            Color fc;
            if (fill == null || fill.Style == eFillStyle.NoFill)
            {
                //Set fallback nullcolor
                if (nullColor != null && fill != null && fill.IsEmpty)
                {
                    fc = nullColor.Value;
                }


                if (styleFillColor == null)
                {
                    //There is no Style-Specified color. Or rather. There is no styleSheet inside of the Chart folder. Themed Fill should be applied if it exists
                    //Fallback to theme
                    if (theme.FormatScheme.BackgroundFillStyle != null)
                    {
                        
                        //Usually, at least for chart objects if the theme fill is not NoFill it is Subtle
                        var subtleBg = theme.FormatScheme.BackgroundFillStyle[0];
                        if (subtleBg.IsEmpty == false)
                        {
                            if (subtleBg.Style == eFillStyle.SolidFill)
                            {
                                if (subtleBg.SolidFill.Color.ColorType == eDrawingColorType.Scheme)
                                {
                                    //The theme color is PhClr which is fallback color to style.
                                    //Style does not exist.
                                    //But The base theme schemecolor does.
                                    //Hardcoded defaults to solid fill according to docs is Bg1
                                    //However since PhClr could also be a reference to StyleFillColor which does not exist.
                                    //Fallback to nullcolor as extra backup

                                    if (nullColor == null)
                                    {
                                        //return string.Empty;

                                        var bg1 = theme.ColorScheme.GetColorByEnum(eSchemeColor.Background1);
                                        fc = tc.ColorConverter.GetThemeColor(bg1);
                                    }
                                    else
                                    {
                                        fc = nullColor.Value;
                                    }
                                }
                                else 
                                {
                                    fc = subtleBg.Color;
                                }
                            }
                            else
                            {
                                //alternatively accent 1
                                fc = subtleBg.Color;
                            }
                        }
                        else
                        {
                            fc = subtleBg.Color;
                        }
                    }
                    else
                    {
                       return string.Empty;
                    }
                }
                else
                {
                    if (styleFillColor.ColorType == eDrawingColorType.Scheme)
                    {
                        var bg1 = theme.ColorScheme.GetColorByEnum(styleFillColor.SchemeColor.Color);
                        fc = bg1.GetColor();
                    }
                    else
                    {
                        if(fill != null && fill.Style != eFillStyle.NoFill)
                        {
                            fc = tc.ColorConverter.GetThemeColor(theme, fill.SolidFill?.Color, styleFillColor);
                        }
                        else
                        {
                            return string.Empty;
                        }
                    }
                }
            }
            else if (fill.Style == eFillStyle.SolidFill)
            {
                fc = fill.Color;
                tc.ColorConverter.GetThemeColor(theme, fill.SolidFill.Color);
                //Send in styleFill as well since a solid fill can refer to style color
                fc = tc.ColorConverter.GetThemeColor(theme, fill.SolidFill.Color, styleFillColor);
            }
            else
            {
                return string.Empty;
            }

            fc = tc.ColorConverter.GetAdjustedColor(fillColorSource, fc);
            if (fc.A < 255 && fc != Color.Empty)
            {
                opacity = fc.A / 255D;
            }
            return "#" + fc.ToArgb().ToString("x8").Substring(2);
        }
    }

}
