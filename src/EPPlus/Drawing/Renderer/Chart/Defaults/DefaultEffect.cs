/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  07/12/2026         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using EPPlus.DrawingRenderer.RenderItems;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Style.Effect;
using OfficeOpenXml.Drawing.Style.ThreeD;
using OfficeOpenXml.Drawing.Theme;

namespace OfficeOpenXml.Drawing.Renderer.Chart.Defaults
{
    internal static class DefaultChartEffect
    {
        /// <summary>
        /// The index of the intense effect style in the theme's effect style list.
        /// </summary>
        const int IntenseEffectStyleIndex = 2;

        /// <summary>
        /// Gets the effects (glow, shadow etc.) for a data point or serie. 
        /// An effect list on the data point or the serie overrides the default of the legacy chart style (c:style), even if it is empty.
        /// </summary>
        /// <returns>The effects to apply or null if there are none</returns>
        internal static ExcelDrawingEffectStyle GetEffect(ExcelChart chart, ExcelTheme theme, ExcelDrawingEffectStyle serieEffect, ExcelDrawingEffectStyle dataPointEffect = null)
        {
            if (dataPointEffect != null && dataPointEffect.HasEffectList)
            {
                return dataPointEffect;
            }
            if (serieEffect != null && serieEffect.HasEffectList)
            {
                return serieEffect;
            }
            return GetIntenseThemeEffectStyle(chart, theme)?.Effect;
        }

        /// <summary>
        /// Gets the top bevel for a data point or serie. 
        /// An sp3d element on the data point or the serie overrides the default of the legacy chart style (c:style).
        /// </summary>
        /// <returns>The bevel or null if there is no bevel</returns>
        internal static RenderBevelEffect GetTopBevel(ExcelChart chart, ExcelTheme theme, ExcelDrawing3D serieThreeD, ExcelDrawing3D dataPointThreeD = null)
        {
            if (dataPointThreeD != null && dataPointThreeD.HasShape3D)
            {
                return GetBevel(dataPointThreeD);
            }
            if (serieThreeD != null && serieThreeD.HasShape3D)
            {
                return GetBevel(serieThreeD);
            }
            return GetDefaultTopBevel(chart, theme);
        }

        /// <summary>
        /// The legacy (Excel 2007) chart styles in row 4 (25-32) and row 6 (41-48) of the style gallery uses the intense effect, which has a top bevel.
        /// If the theme's intense effect style has a bevel (as in the Office 2007 theme) it is used. 
        /// Otherwise Excel applies a circle bevel of 5pt x 2pt, as the Office 2013+ themes have no 3D properties. 
        /// Verified against Excel for style 26 and 42.
        /// </summary>
        internal static RenderBevelEffect GetDefaultTopBevel(ExcelChart chart, ExcelTheme theme)
        {
            var themeStyle = GetIntenseThemeEffectStyle(chart, theme);
            if (themeStyle == null) return null;
            if (themeStyle.ThreeD.HasTopBevel)
            {
                return GetBevel(themeStyle.ThreeD);
            }
            return new RenderBevelEffect() { Width = 5, Height = 2, BevelType = RenderBevelType.Circle };
        }

        /// <summary>
        /// Returns the theme's intense effect style if the chart uses a legacy chart style with the intense effect.
        /// </summary>
        private static ExcelThemeEffectStyle GetIntenseThemeEffectStyle(ExcelChart chart, ExcelTheme theme)
        {
            var chartStyle = (int)chart.Style;
            if ((chartStyle >= 25 && chartStyle <= 32) || (chartStyle >= 41 && chartStyle <= 48))
            {
                var effectStyles = theme?.FormatScheme?.EffectStyle;
                if (effectStyles != null && effectStyles.Count > IntenseEffectStyleIndex)
                {
                    return effectStyles[IntenseEffectStyleIndex];
                }
            }
            return null;
        }

        private static RenderBevelEffect GetBevel(ExcelDrawing3D threeD)
        {
            if (threeD.HasTopBevel == false) return null;
            var bevel = threeD.TopBevel;
            if (bevel.BevelType == eBevelPresetType.None || bevel.Width <= 0) return null;
            return new RenderBevelEffect()
            {
                Width = bevel.Width,
                Height = bevel.Height,
                BevelType = ToRenderBevelType(bevel.BevelType)
            };
        }

        private static RenderBevelType ToRenderBevelType(eBevelPresetType type)
        {
            switch (type)
            {
                case eBevelPresetType.Angle: return RenderBevelType.Angle;
                case eBevelPresetType.ArtDeco: return RenderBevelType.ArtDeco;
                case eBevelPresetType.Convex: return RenderBevelType.Convex;
                case eBevelPresetType.CoolSlant: return RenderBevelType.CoolSlant;
                case eBevelPresetType.Cross: return RenderBevelType.Cross;
                case eBevelPresetType.Divot: return RenderBevelType.Divot;
                case eBevelPresetType.HardEdge: return RenderBevelType.HardEdge;
                case eBevelPresetType.RelaxedInset: return RenderBevelType.RelaxedInset;
                case eBevelPresetType.Riblet: return RenderBevelType.Riblet;
                case eBevelPresetType.Slope: return RenderBevelType.Slope;
                case eBevelPresetType.SoftRound: return RenderBevelType.SoftRound;
                default: return RenderBevelType.Circle;
            }
        }
    }
}
