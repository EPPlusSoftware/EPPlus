using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.Export.ImageRenderer.Svg.Chart;
using EPPlus.Export.ImageRenderer.Utils;
using EPPlusImageRenderer;
using EPPlusImageRenderer.RenderItems;
using EPPlusImageRenderer.Svg;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using System;
using System.Collections.Generic;
using System.Drawing;

namespace OfficeOpenXml.Drawing.Renderer.Chart
{
    internal class LineMarkerHelper
    {

        internal static RenderItem GetMarkerItem(ChartRenderer sc, ExcelLineChartSerie ls, ExcelChartMarker marker, double x, double y, bool isLegend, int index)
        {
            RenderItem item = GetMarkerRenderItem(sc, x, y, isLegend, marker, ls, index);
            var style = item?.Style;
            if (style != null)
            { 
                if (marker.Fill.IsEmpty == false)
                {
                    style.SetDrawingPropertiesFill(sc.Theme, marker.Fill, sc.Chart.StyleManager.Style?.DataPointMarker.FillReference.Color, UserSpaceSettings.ObjectBoundingBox);
                }
                else if (ls.Fill.IsEmpty)
                {
                    style.SetDrawingPropertiesFillBasic(sc.Theme, ls.Fill, sc.Chart.StyleManager.Style?.DataPointMarker.FillReference.Color, UserSpaceSettings.ObjectBoundingBox, ChartDrawingObject.GetLegacySeriesColor(sc.Theme, sc.Chart, ls.Index, ChartDrawingObject.GetLegacySeriesCount(sc.Chart)) ?? ChartTypeDrawer.GetVaryColor(sc.Theme, null, ls.Index, ls.NumberOfItems, sc.Chart.Series.Count == 1));
                }
                else
                {
                    style?.SetDrawingPropertiesFill(sc.Theme, ls.Fill, sc.Chart.StyleManager.Style?.DataPointMarker.FillReference.Color, UserSpaceSettings.ObjectBoundingBox);
                }

                if (marker.Border.IsEmpty && IsLegacyAutoMarker(sc, marker))
                {
                    //Legacy chart styles outline the marker with 1pt in the series color.
                    var legacyColor = ChartDrawingObject.GetLegacySeriesColor(sc.Theme, sc.Chart, ls.Index, ChartDrawingObject.GetLegacySeriesCount(sc.Chart));
                    if (legacyColor.HasValue)
                    {
                        style.SetDrawingPropertiesBorder(sc.Theme, marker.Border, null, true, () => legacyColor, 1d);
                    }
                }
                else if (marker.Border.IsEmpty==false)
                {
                    if (marker.Border.Fill.IsEmpty)
                    {
                        //Datapoints including markers actually have a way more complex fallback TODO: Handle later.
                        style.SetDrawingPropertiesBorder(sc.Theme, ls.Border, sc.Chart.StyleManager.Style?.DataPointMarker.BorderReference.Color, ls.Border.Fill.Style != eFillStyle.NoFill, () => sc.Theme.FormatScheme.BorderStyle[0].Fill.Color, 0.75d);
                    }
                    else
                    {
                        //Datapoints including markers actually have a way more complex fallback TODO: Handle later.
                        style.SetDrawingPropertiesBorder(sc.Theme, marker.Border, sc.Chart.StyleManager.Style?.DataPointMarker.BorderReference.Color, ls.Marker.Border.Fill.Style != eFillStyle.NoFill, () => sc.Theme.FormatScheme.BorderStyle[0].Fill.Color, 0.75d);
                    }
                }
            }
            return item;
        }

        private static RenderItem GetMarkerRenderItem(ChartRenderer sc, double x, double y, bool isLegend, ExcelChartMarker m, ExcelLineChartSerie ls, int index)
        {
            RenderItem item;
            var size = (float)GetMarkerSize(sc, m, isLegend);
            var halfSize = size / 2;
            var xPath = x;
            var yPath = y;
            eMarkerStyle style;
            if (ls.HasMarker()==false)
            {
                var symbol = index % 9;
                switch(symbol)
                {
                    case 0:
                        style = eMarkerStyle.Diamond;
                        break;
                    case 1:
                        style = eMarkerStyle.Square;
                        break;
                    case 2:
                        style = eMarkerStyle.Triangle;
                        break;
                    case 3:
                        style = eMarkerStyle.X;
                        break;
                    case 4:
                        style = eMarkerStyle.Star;
                        break;
                    case 5:
                        style = eMarkerStyle.Circle;
                        break;
                    case 6:
                        style = eMarkerStyle.Plus;
                        break;
                    case 7:
                        style = eMarkerStyle.Dash;
                        break;
                    case 8:
                    default:
                        style = eMarkerStyle.Dot;
                        break;
                }
            }
            else 
            {
                style = m.Style;
            }
            switch (style)
            {
                case eMarkerStyle.Circle:
                    item = new EllipseRenderItem(sc.Bounds)
                    {
                        Rx = halfSize,
                        Ry = halfSize,
                        Cx = x,
                        Cy = y
                    };
                    break;
                case eMarkerStyle.Triangle:
                    item = new PathRenderItem(sc.Bounds);
                    var cmd = new PathCommand(PathCommandType.Move, new double[] { xPath + halfSize, yPath + halfSize, xPath, yPath - halfSize, xPath - halfSize, yPath + halfSize });
                    ((PathRenderItem)item).Commands.Add(cmd);
                    ((PathRenderItem)item).Commands.Add(new PathCommand(PathCommandType.End));
                    break;
                case eMarkerStyle.Diamond:
                    item = new PathRenderItem(sc.ChartArea.Rectangle);
                    cmd = new PathCommand(PathCommandType.Move, new double[] { (xPath - halfSize), yPath, xPath, yPath + halfSize, xPath + halfSize, yPath, xPath, yPath - halfSize });
                    ((PathRenderItem)item).Commands.Add(cmd);
                    ((PathRenderItem)item).Commands.Add(new PathCommand(PathCommandType.End));
                    break;
                case eMarkerStyle.Dot:
                case eMarkerStyle.Dash:
                    if (isLegend)
                    {
                        item = null;
                    }
                    else
                    {
                        if (m.Style == eMarkerStyle.Dot)
                        {
                            item = new RectRenderItem(sc.Bounds)
                            {
                                Left = x,
                                Top = y - size / 8,
                                Width = size / 2,
                                Height = size / 4
                            };
                        }
                        else //Dash
                        {
                            item = new RectRenderItem(sc.Bounds)
                            {
                                Left = x - size / 2,
                                Top = y - size / 8,
                                Width = size,
                                Height = size / 4
                            };
                        }
                    }
                    break;
                case eMarkerStyle.Square:
                    item = new RectRenderItem(sc.Bounds)
                    {
                        Left = x - size / 2,
                        Top = y - size / 2,
                        Width = size,
                        Height = size
                    };
                    break;
                case eMarkerStyle.Plus:
                case eMarkerStyle.Star:
                case eMarkerStyle.X:
                    var pathItem = new PathRenderItem(sc.Bounds);
                    if (m.Style == eMarkerStyle.Star)
                    {
                        pathItem.Commands.Add(new PathCommand(PathCommandType.Move, new double[] { xPath - halfSize, yPath - halfSize, xPath + halfSize, yPath + halfSize }));
                        pathItem.Commands.Add(new PathCommand(PathCommandType.End));
                        pathItem.Commands.Add(new PathCommand(PathCommandType.Move, new double[] { xPath, yPath + halfSize, xPath, yPath - halfSize }));
                        pathItem.Commands.Add(new PathCommand(PathCommandType.End));
                        pathItem.Commands.Add(new PathCommand(PathCommandType.Move, new double[] { xPath + halfSize, yPath - halfSize, xPath - halfSize, yPath + halfSize }));
                        pathItem.Commands.Add(new PathCommand(PathCommandType.End));

                    }
                    else if (m.Style == eMarkerStyle.X)
                    {
                        pathItem.Commands.Add(new PathCommand(PathCommandType.Move, new double[] { xPath - halfSize, yPath - halfSize, xPath + halfSize, yPath + halfSize }));
                        pathItem.Commands.Add(new PathCommand(PathCommandType.End));

                        pathItem.Commands.Add(new PathCommand(PathCommandType.Move, new double[] { xPath - halfSize, yPath + halfSize, xPath + halfSize, yPath - halfSize }));
                        pathItem.Commands.Add(new PathCommand(PathCommandType.End));
                    }
                    else
                    {
                        pathItem.Commands.Add(new PathCommand(PathCommandType.Move, new double[] { xPath, yPath - halfSize, xPath, yPath + halfSize }));
                        pathItem.Commands.Add(new PathCommand(PathCommandType.End));

                        pathItem.Commands.Add(new PathCommand(PathCommandType.Move, new double[] { xPath - halfSize, yPath, xPath + halfSize, yPath }));
                        pathItem.Commands.Add(new PathCommand(PathCommandType.End));
                    }
                    item = pathItem;
                    break;
                default:
                    item = null;
                    break;
            }

            return item;
        }

        /// <summary>
        /// Marker size of a legacy chart style (no chart style part) without an explicit size, in points.
        /// Excel scales the automatic marker with the line width: (line width + 1) * 24/11 pt.
        /// Verified against Excel's svg export: 3pt lines (style 1 and 5) give 8.73pt, 5pt lines (style 34) give 13.09pt markers.
        /// </summary>
        const double LegacyMarkerSizeFactor = 24D / 11D;
        /// <summary>
        /// Legend marker size of a legacy chart style without an explicit size, in points (26 Excel svg units, about 7.6 pixels).
        /// </summary>
        const double LegacyLegendMarkerSize = 312D / 55D;
        /// <summary>
        /// Gets the marker size in points.
        /// </summary>
        internal static double GetMarkerSize(ChartRenderer sc, ExcelChartMarker m, bool isLegend)
        {
            if (IsLegacyAutoMarker(sc, m))
            {
                if (isLegend) return LegacyLegendMarkerSize;
                return (ChartDrawingObject.GetLegacyLineSeriesWidth((int)sc.Chart.Style) + 1D) * LegacyMarkerSizeFactor;
            }
            float maxSize = isLegend ? 7f : float.MaxValue;
            return m.Size > maxSize ? maxSize : m.Size;
        }
        private static bool IsLegacyAutoMarker(ChartRenderer sc, ExcelChartMarker m)
        {
            return m.HasSize == false && sc.Chart.StyleManager?.Style == null;
        }

        internal static RenderItem GetMarkerBackground(ChartRenderer sc, ExcelLineChartSerie ls,  double x, double y, bool isLegend)
        {
            RenderItem item;
            var m = ls.Marker;
            var size = (float)GetMarkerSize(sc, m, isLegend);
            item = new RectRenderItem(sc.Bounds)
            {
                Left = x - (size / 2),
                Top = y - (size / 2),
                Width = size,
                Height = size
            };
            item.Style.SetDrawingPropertiesFill(sc.Theme, ls.Marker.Fill, sc.Chart.StyleManager.Style.DataPointMarker.FillReference.Color, UserSpaceSettings.ObjectBoundingBox);
            return item;
        }

    }
}
