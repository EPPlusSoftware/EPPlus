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
using System;
using System.Drawing;

namespace OfficeOpenXml.Drawing.Renderer.Chart.Defaults
{
    /// <summary>
    /// Defaults for the legacy (Excel 2007) chart styles (c:style) that use the intense effect: row 4 (25-32) and row 6 (41-48) of the style gallery.
    /// Verified against Excel for style 26 and 42.
    /// </summary>
    internal static class DefaultChartEffect
    {
        /// <summary>
        /// The index of the intense style in the theme's fill and effect style lists.
        /// </summary>
        const int IntenseStyleIndex = 2;

        /// <summary>
        /// If the chart uses a legacy chart style with the intense effect.
        /// </summary>
        internal static bool IsIntenseLegacyStyle(ExcelChart chart)
        {
            var chartStyle = (int)chart.Style;
            return (chartStyle >= 25 && chartStyle <= 32) || (chartStyle >= 41 && chartStyle <= 48);
        }

        /// <summary>
        /// Gets the explicit effects (glow, shadow etc.) of a data point or serie. 
        /// An effect list on the data point or the serie overrides the default of the legacy chart style, even if it is empty.
        /// </summary>
        /// <returns>The effects or null if neither the data point nor the serie has an effect list</returns>
        internal static ExcelDrawingEffectStyle GetEffect(ExcelDrawingEffectStyle serieEffect, ExcelDrawingEffectStyle dataPointEffect = null)
        {
            if (dataPointEffect != null && dataPointEffect.HasEffectList)
            {
                return dataPointEffect;
            }
            if (serieEffect != null && serieEffect.HasEffectList)
            {
                return serieEffect;
            }
            return null;
        }

        /// <summary>
        /// The outer shadow of the legacy chart styles with the intense effect.
        /// Excel uses the Office 2007 intense effect (black 35%, blurRad 40000, dist 23000, dir 90 degrees), not the theme's effect style.
        /// Verified against Excel's svg export of style 26: alpha 0.349, blur standard deviation 1.05pt (blurRad / 3) and about 1.8pt down.
        /// </summary>
        /// <returns>The shadow or null if the chart style has no default shadow</returns>
        internal static RenderShadowEffect GetDefaultOuterShadow(ExcelChart chart)
        {
            if (IsIntenseLegacyStyle(chart) == false) return null;
            return new RenderShadowEffect()
            {
                OuterShadowEffectColor = Color.FromArgb(89, 0, 0, 0),   //35%
                BlurRadius = 40000D / ExcelDrawing.EMU_PER_POINT,       //3.15pt
                Distance = 23000D / ExcelDrawing.EMU_PER_POINT,         //1.81pt
                Direction = 90
            };
        }

        /// <summary>
        /// The default fill of data points in the legacy chart styles with the intense effect: the theme's intense fill style, 
        /// with the data point color as placeholder color (phClr). In the Office 2013+ themes this is a vertical gradient.
        /// </summary>
        /// <returns>The fill or null if the chart style has no default fill</returns>
        internal static ExcelDrawingFill GetDefaultFill(ExcelChart chart, ExcelTheme theme)
        {
            if (IsIntenseLegacyStyle(chart) == false) return null;
            var fillStyles = theme?.FormatScheme?.FillStyle;
            if (fillStyles != null && fillStyles.Count > IntenseStyleIndex)
            {
                return fillStyles[IntenseStyleIndex];
            }
            return null;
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
        /// The top bevel of the legacy chart styles with the intense effect.
        /// If the theme's intense effect style has a bevel (as in the Office 2007 theme) it is used. 
        /// Otherwise Excel applies a circle bevel of 5pt x 2pt, as the Office 2013+ themes have no 3D properties. 
        /// </summary>
        internal static RenderBevelEffect GetDefaultTopBevel(ExcelChart chart, ExcelTheme theme)
        {
            if (IsIntenseLegacyStyle(chart) == false) return null;
            var effectStyles = theme?.FormatScheme?.EffectStyle;
            if (effectStyles != null && effectStyles.Count > IntenseStyleIndex && effectStyles[IntenseStyleIndex].ThreeD.HasTopBevel)
            {
                return GetBevel(effectStyles[IntenseStyleIndex].ThreeD);
            }
            return new RenderBevelEffect() { Width = 5, Height = 2, BevelType = RenderBevelType.Circle, LightRotation = 20 };
        }

        private static RenderBevelEffect GetBevel(ExcelDrawing3D threeD)
        {
            if (threeD.HasTopBevel == false) return null;
            var bevel = threeD.TopBevel;
            if (bevel.BevelType == eBevelPresetType.None || bevel.Width <= 0) return null;
            var ret = new RenderBevelEffect()
            {
                Width = bevel.Width,
                Height = bevel.Height,
                BevelType = ToRenderBevelType(bevel.BevelType)
            };
            SetScene(ret, threeD);
            return ret;
        }

        /// <summary>
        /// Sets the light rig, direction, rotation and material. Without a light rig Excel uses threePt from the top.
        /// The getters do not create any xml.
        /// </summary>
        private static void SetScene(RenderBevelEffect bevel, ExcelDrawing3D threeD)
        {
            if (Enum.TryParse(threeD.MaterialType.ToString(), out RenderMaterialType material)) bevel.Material = material;
            if (threeD.HasLightRig == false) return;
            var lightRig = threeD.Scene.LightRig;
            if (Enum.TryParse(lightRig.RigType.ToString(), out RenderLightRigType rig)) bevel.LightRig = rig;
            if (Enum.TryParse(lightRig.Direction.ToString(), out RenderLightDirection direction)) bevel.LightDirection = direction;
            bevel.LightRotation = lightRig.Rotation.Revolution;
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