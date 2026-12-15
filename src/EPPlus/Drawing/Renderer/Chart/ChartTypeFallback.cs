/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  14/12/2026         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using EPPlus.DrawingRenderer.RenderItems;
using EPPlusImageRenderer.RenderItems;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Theme;

namespace OfficeOpenXml.Drawing.Renderer.Chart
{
    /// <summary>
    /// 3D charts are rendered as their 2D counterparts. Apart from the 3D effect (view3D, shapes, gap depth, floor and walls)
    /// they hold the same data and formatting, so a flat chart shows the same information.
    /// </summary>
    internal static class ChartTypeFallback
    {
        /// <summary>
        /// The chart type used to render a chart type. 3D bar, column, line and pie types are mapped to the 2D type, other types are returned as they are.
        /// Columns with standard grouping (series placed in depth) are rendered as clustered columns.
        /// </summary>
        internal static eChartType GetRenderChartType(eChartType type)
        {
            switch (type)
            {
                case eChartType.Column3D:
                case eChartType.ColumnClustered3D:
                case eChartType.ConeCol:
                case eChartType.ConeColClustered:
                case eChartType.CylinderCol:
                case eChartType.CylinderColClustered:
                case eChartType.PyramidCol:
                case eChartType.PyramidColClustered:
                    return eChartType.ColumnClustered;
                case eChartType.ColumnStacked3D:
                case eChartType.ConeColStacked:
                case eChartType.CylinderColStacked:
                case eChartType.PyramidColStacked:
                    return eChartType.ColumnStacked;
                case eChartType.ColumnStacked1003D:
                case eChartType.ConeColStacked100:
                case eChartType.CylinderColStacked100:
                case eChartType.PyramidColStacked100:
                    return eChartType.ColumnStacked100;
                case eChartType.BarClustered3D:
                case eChartType.ConeBarClustered:
                case eChartType.CylinderBarClustered:
                case eChartType.PyramidBarClustered:
                    return eChartType.BarClustered;
                case eChartType.BarStacked3D:
                case eChartType.ConeBarStacked:
                case eChartType.CylinderBarStacked:
                case eChartType.PyramidBarStacked:
                    return eChartType.BarStacked;
                case eChartType.BarStacked1003D:
                case eChartType.ConeBarStacked100:
                case eChartType.CylinderBarStacked100:
                case eChartType.PyramidBarStacked100:
                    return eChartType.BarStacked100;
                case eChartType.Line3D:
                    return eChartType.Line;
                case eChartType.Pie3D:
                    return eChartType.Pie;
                case eChartType.PieExploded3D:
                    return eChartType.PieExploded;
                default:
                    return type;
            }
        }

        internal static eChartType GetRenderChartType(ExcelChart chart)
        {
            return GetRenderChartType(chart.ChartType);
        }

        /// <summary>
        /// A 3D line is drawn as a ribbon, colored by the series fill. The line (a:ln) is the outline of the ribbon and often has no fill.
        /// When the series has a solid fill and no line of its own, the 2D line gets the fill color.
        /// </summary>
        internal static void ApplyLine3DRibbonColor(RenderItemStyle style, ExcelTheme theme, ExcelChart chartType, ExcelChartStandardSerie serie)
        {
            if (chartType == null || chartType.ChartType != eChartType.Line3D || serie == null) return;
            if (serie.Fill.Style != eFillStyle.SolidFill) return;
            if (serie.Border.IsEmpty == false && serie.Border.Fill.Style != eFillStyle.NoFill) return;

            var color = DrawingRenderItemExtentions.GetFillNew(serie.Fill, theme, null, style.BorderColorSource, out double opacity, () => null, out _);
            if (string.IsNullOrEmpty(color)) return;
            style.BorderColor = color;
            style.BorderOpacity = opacity;
            style.BorderGradientFill = null;
        }
    }
}
