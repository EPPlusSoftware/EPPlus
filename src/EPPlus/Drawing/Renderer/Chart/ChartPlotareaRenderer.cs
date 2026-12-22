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
using EPPlus.Export.ImageRenderer.Svg.Chart;
using EPPlusImageRenderer.RenderItems;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart.Defaults;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Text;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using EPPlus.Graphics;
using System.Data;
using OfficeOpenXml.Drawing.Renderer.Chart;

namespace EPPlusImageRenderer.Svg
{
    internal class ChartPlotareaRenderer : ChartDrawingObjectWithBackground
    {
        public ChartPlotareaRenderer(ChartRenderer sc) : base(sc)
        {
        }
        public List<ChartTypeDrawer> ChartTypeDrawers { get; set; } 
        public GroupRenderItem Group { get; private set; }
        public List<RenderItem> MajorGridlinePositions { get; set; }
        public List<RenderItem> MinorGridlinePositions { get; set; }

        ExcelChartPlotArea _pa;

        internal void SetPlotAreaRectangle()
        {
            _pa = Chart.PlotArea;
            BottomMargin = LeftMargin = 10.5;     //14px
            //Calibrated against Excel (LegendGap workbooks): the plot area starts 11pt (14.67px) below the top of the chart
            //and ends 11pt from its right edge, plus half the last label of a horizontal value axis (see GetLastLabelOverhang).
            TopMargin = RightMargin = 11;
            Group = new GroupRenderItem(ChartRenderer.Bounds)
            {
                Name = "PlotArea",
                ClipToBounds = true
            };

            var rect = GetPlotareaRect();
            if (ChartRenderer.Legend != null &&
                (Chart.Legend.Position == eLegendPosition.Right || Chart.Legend.Position == eLegendPosition.Left) &&
                ((ExcelChartStandard)Chart).Legend.Layout.HasLayout == false)
            {
                double legendTop;
                if (ChartRenderer.Legend.IsExcelVerticalLayout && ChartRenderer.Title == null)
                {
                    //Excel centers a left or right legend on the chart height, not on the plot area (LegendGap workbooks).
                    legendTop = ChartRenderer.ChartArea.Rectangle.Height / 2 - ChartRenderer.Legend.Rectangle.Height / 2;
                }
                else
                {
                    legendTop = Group.Top + rect.Height / 2 - ChartRenderer.Legend.Rectangle.Height / 2;
                }
                //Keep the legend inside the chart area, also if the plot area is very small.
                var maxTop = ChartRenderer.ChartArea.Rectangle.Height - ChartRenderer.Legend.Rectangle.Height - ChartRenderer.Legend.BottomMargin;
                legendTop = Math.Max(Math.Min(legendTop, maxTop), ChartRenderer.Legend.TopMargin);
                ChartRenderer.Legend.Rectangle.Top = legendTop;
            }

            var backWall = GetBackWall();
            if (backWall == null)
            {
                rect.Style.SetDrawingPropertiesFill(ChartRenderer.Theme, _pa.Fill, ChartRenderer.Chart.StyleManager.Style?.PlotArea.FillReference.Color, UserSpaceSettings.ObjectBoundingBox, DefaultFillColor);
                rect.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, _pa.Border, ChartRenderer.Chart.StyleManager.Style?.PlotArea.BorderReference.Color, _pa.Border.Fill.Style != eFillStyle.NoFill, GetDefaultBorderColor, 0.75);
            }
            else
            {
                //A 3D chart rendered as 2D: the back wall is behind the series, as the plot area of a 2D chart.
                rect.Style.SetDrawingPropertiesFill(ChartRenderer.Theme, backWall.Fill, ChartRenderer.Chart.StyleManager.Style?.Wall.FillReference.Color, UserSpaceSettings.ObjectBoundingBox, DefaultFillColor);
                rect.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, backWall.Border, ChartRenderer.Chart.StyleManager.Style?.Wall.BorderReference.Color, backWall.Border.Fill.Style != eFillStyle.NoFill, GetDefaultBorderColor, 0.75);
            }
            Rectangle = rect;
            Rectangle.Name = "PlotArea_Rectangle";
        }

        /// <summary>
        /// In a 3D chart the plot area usually has no fill and the color is on the walls.
        /// When a 3D bar, column or line chart is rendered as 2D, the back wall is used for the plot area,
        /// unless the plot area has a fill of its own or the back wall has no formatting.
        /// Pie charts have no walls.
        /// </summary>
        private ExcelChartSurface GetBackWall()
        {
            var chart = ChartRenderer.Chart;
            if (chart.IsType3D() == false || chart.IsTypePieDoughnut() || chart.BackWall == null) return null;
            if (_pa.Fill.IsEmpty == false || _pa.Border.IsEmpty == false) return null;
            if (chart.BackWall.Fill.IsEmpty && chart.BackWall.Border.IsEmpty) return null;
            return chart.BackWall;
        }

        private RectRenderItem GetPlotareaRect()
        {
            RectRenderItem rect;
            if (_pa.Layout.HasLayout)
            {
                rect = GetRectFromManualLayout(ChartRenderer, _pa.Layout);
                Group.Top = rect.Top;
                Group.Left = rect.Left;
                rect.Top = rect.Left = 0;
                rect.Parent = Group;
            }
            else
            {
                Group.Top = GetPlotAreaTop();
                Group.Left = GetPlotAreaLeft();
                rect = new RectRenderItem(Group)
                {
                    Top = 0,
                    Left = 0
                };
                rect.Width = GetPlotAreaWidth(rect);
                rect.Height = GetPlotAreaHeight(rect);
            }

            return rect;
        }

        internal double GetPlotAreaHeight(RectRenderItem rect)
        {
            var bottomAxis = GetAxisActualByPosition(eActualAxisPosition.Bottom, 0);
            double vaHeight = 0;
            //The header row of the data table replaces the labels of the category axis.
            var labelsInDataTable = ChartRenderer.HasDataTable && ChartRenderer.DataTable != null && ChartRenderer.DataTable.IsHeaderBottomAxis;
            if (labelsInDataTable)
            {
                vaHeight = bottomAxis?.Title?.GetHeightOverlay(0) ?? GetAxisByPosition(eAxisPosition.Bottom)?.Title?.GetHeightOverlay(0) ?? 0D;
            }
            else if (bottomAxis!=null && bottomAxis.Axis.LabelPosition != eTickLabelPosition.None)
            {
                var bottomSecondAxis = GetAxisActualByPosition(eActualAxisPosition.Bottom, 1);
                if(bottomSecondAxis==null)
                {
                    var secAxis = ChartRenderer.SecondHorizontalAxis;
                    if (secAxis != null && secAxis.Axis.Deleted==true && secAxis.Axis.Title!=null)  //Secondary axis is deleted, but the axis title is visible. The title will be printed under the primary axis title.
                    {
                        vaHeight = secAxis.Title?.Rectangle?.Height??0D;
                    }
                }
                
                vaHeight += (bottomAxis.Rectangle?.Height ?? 0D) + (bottomAxis.Title?.GetHeightOverlay(0) ?? 0D) + (bottomAxis.DisplayUnitTitle?.TextBox.GetActualHeight() ?? 0D) + (bottomSecondAxis?.Rectangle?.Height ?? 0D);
            }
            else
            {
                var bottomAx = GetAxisByPosition(eAxisPosition.Bottom);
                if(bottomAx!=null) //Title is always placed on bottom.
                {
                    vaHeight = bottomAx.Title?.GetHeightOverlay(0) ?? 0D;
                }
            }
            if (Chart.Legend?.Position == eLegendPosition.Bottom && Chart.Legend.Overlay==false)
            {
                vaHeight += ChartRenderer.Legend.LayoutRectangle.Height + ChartRenderer.Legend.TopMargin;
            }
            var bottomMargin = BottomMargin;
            if(ChartRenderer.HasDataTable)
            {
                //The plot area width decides the column width, and so how the headers wrap and how high the data table is.
                ChartRenderer.DataTable.FitToPlotAreaWidth(rect.Width);
                vaHeight += ChartRenderer.DataTable.Rectangle.Height + (labelsInDataTable ? 0D : ChartRenderer.DataTable.TopMargin);
                bottomMargin = ChartDataTableRenderer.ChartBottomOffset;
            }
            return ChartRenderer.Bounds.Height - rect.GlobalTop - vaHeight - bottomMargin;
        }

        internal double GetPlotAreaWidth(RectRenderItem rect)
        {
            var lp = ChartRenderer.Chart.Legend?.Position;
            var legendOnRight = (lp == eLegendPosition.Right || lp == eLegendPosition.TopRight) && ChartRenderer.Legend != null && ChartRenderer.Legend.Overlay == false;
            double right;
            if (legendOnRight && ChartRenderer.Legend.IsExcelVerticalLayout)
            {
                //Excel leaves a fixed gap between the plot area and the legend keys, plus half the last label of a horizontal value axis.
                right = ChartRenderer.Legend.LayoutRectangle.Left + ChartRenderer.Legend.LeftMargin - ChartLegendRenderer.PlotAreaToKeyGap;
            }
            else if (legendOnRight)
            {
                right = ChartRenderer.ChartArea.Rectangle.Width - ChartRenderer.Legend.LayoutRectangle.Width - RightMargin;
            }
            else
            {
                right = ChartRenderer.ChartArea.Rectangle.Width - RightMargin;
            }

            //The left edge the plot area actually got (GetPlotAreaLeft): includes the legend, the left axes and the rotated-label overflow.
            var left = rect.GlobalLeft;
            var rightAxisWidth = GetVerticalAxesSpace(eActualAxisPosition.Right);

            if (ChartRenderer.HorizontalAxis != null && ChartRenderer.HorizontalAxis.AxisValues != null)
            {
                var width = right - rightAxisWidth - rect.GlobalLeft;
                //Reserve space for the last label that will be on the tick label instead of Middle of the category.
                if (ChartRenderer.HorizontalAxis != null && ChartRenderer.VerticalAxis.Axis.CrossBetween == eCrossBetween.MidCat)
                {
                    var minusPA = width / ChartRenderer.HorizontalAxis.AxisValues.Count / 2;
                    if (minusPA > rightAxisWidth)
                    {
                        rightAxisWidth = minusPA;
                    }
                }
                if (ChartRenderer.SecondHorizontalAxis != null && ChartRenderer.SecondVerticalAxis.Axis.CrossBetween == eCrossBetween.MidCat)
                {
                    var minusSA = width / ChartRenderer.SecondHorizontalAxis.AxisValues.Count / 2;
                    if (minusSA > rightAxisWidth)
                    {
                        rightAxisWidth = minusSA;
                    }
                }
            }
            if(ChartRenderer.HasDataTable && ChartRenderer.DataTable!=null && ChartRenderer.DataTable.IsHeaderBottomAxis)
            {
                left = Math.Max(left, ChartRenderer.Plotarea.Rectangle.GlobalLeft); //if the data table is integrated into the cat ax, the plotarea is adjusted for the legend column in the data table. Use plotarea left.
            }
            //Half of the last label of a horizontal value axis reaches past the plot area. Excel keeps it inside the chart.
            var lastLabelOverhang = Math.Max(ChartRenderer.HorizontalAxis?.GetLastLabelOverhang() ?? 0D,
                                             ChartRenderer.SecondHorizontalAxis?.GetLastLabelOverhang() ?? 0D);
            if (lastLabelOverhang > rightAxisWidth)
            {
                rightAxisWidth = lastLabelOverhang;
            }
            return right - rightAxisWidth - left;
        }
        private double GetPlotAreaLeft()
        {
            var left = LeftMargin;
            var legend = ChartRenderer.Chart.Legend;
            if (legend?.Position == eLegendPosition.Left && legend.Overlay == false)
            {
                left += ChartRenderer.Legend.LayoutRectangle.Width + ChartRenderer.Legend.RightMargin;
            }

            if (ChartRenderer.HasDataTable)
            {
                //Excel places the data table at a fixed distance from the chart edge and the plot area right of its first column.
                //Wide axis labels may extend to the left of the data table.
                left += ChartDataTableRenderer.ChartLeftOffset - LeftMargin + ChartRenderer.DataTable.GetFirstColumnWidth();
            }
            else
            {
                left += GetVerticalAxesSpace(eActualAxisPosition.Left);
            }

            //Rotated bottom/top labels may reach left of the axis start; keep them inside the chart area.
            var hAxisOverflow = Math.Max(ChartRenderer.HorizontalAxis?.LabelOverflowLeft ?? 0D,
                                         ChartRenderer.SecondHorizontalAxis?.LabelOverflowLeft ?? 0D);
            return Math.Max(left, LeftMargin + hAxisOverflow);
        }
        private double GetPlotAreaTop()
        {
            double haHeight = 0;
            var topAxis = GetAxisActualByPosition(eActualAxisPosition.Top,0);
            var topSecondAxis = GetAxisActualByPosition(eActualAxisPosition.Top,1);            
            if (topAxis == null)
            {
                //If the axis is not on the top, we should check if there is an axis that has the position on the top. If there is, we should reserve space for the title of the axis. This can happen when LabelPosition is set to Low and the axis is on the bottom, but the position of the axis is set to top.
                topAxis = GetAxisByPosition(eAxisPosition.Top);
                haHeight = (topSecondAxis?.Rectangle?.Height ?? 0D) + (topAxis?.Title?.GetHeightOverlay() ?? 0D) + (topSecondAxis?.DisplayUnitTitle?.TextBox.GetActualHeight() ?? 0D);
            }
            else
            {
                var axisTitleHeight = (topAxis.Title?.GetHeightOverlay() ?? 0D);
                if (topAxis.Axis.LabelPosition == eTickLabelPosition.High && topAxis.Axis.AxisPosition == eAxisPosition.Bottom)
                {
                    //Axis title is left below despite label position being high
                    //See ReadTitleAxisCase test
                    axisTitleHeight = 0;
                }
                haHeight = (topAxis.Rectangle?.RotatedHeight ?? 0D) + (topSecondAxis?.Rectangle?.RotatedHeight ?? 0D) + axisTitleHeight + (topSecondAxis?.DisplayUnitTitle?.TextBox.GetActualHeight() ?? 0D);
            }

            return (Chart.Legend?.Position == eLegendPosition.Top ? ChartRenderer.Legend.GetBottomOverlay(0) : ChartRenderer.Title?.GetBottomOverlay(TopMargin) ?? TopMargin) + haHeight;
        }
        /// <summary>
        /// Space needed beside the plot area on the left or right: the label columns drawn on that side
        /// (AxisTextboxPosition, so tickLblPos high/low is respected), the gap between stacked columns,
        /// and the axis titles drawn on that side (AxisPosition, as PlaceVerticalAxisTitle uses).
        /// </summary>
        private double GetVerticalAxesSpace(eActualAxisPosition side)
        {
            var titleSide = side == eActualAxisPosition.Left ? eAxisPosition.Left : eAxisPosition.Right;
            double space = 0;
            int columns = 0;
            foreach (var ax in new[] { ChartRenderer.VerticalAxis, ChartRenderer.SecondVerticalAxis })
            {
                if (ax == null) continue;
                if (ax.Axis.Deleted == false && ax.Rectangle != null && ax.Axis.LabelPosition != eTickLabelPosition.None &&
                    ax.Axis.AxisTextboxPosition == side)
                {
                    if (columns > 0) space += ax.LeftMargin;   //Gap between stacked columns, see AddTickmarksAndValues.
                    space += ax.Rectangle.Width;
                    columns++;
                    if (ax.DisplayUnitTitle != null) space += ax.DisplayUnitTitle.TextBox.GetActualWidth();
                }
                if (ax.Title != null && ax.Title.Overlay == false && ax.Axis.AxisPosition == titleSide)
                {
                    space += ax.Title.TextBox.GetActualWidth() + 1.5;
                }
            }
            return space;
        }
        private ChartAxisRenderer GetAxisActualByPosition(eActualAxisPosition pos, int index)
        {
            if (ChartRenderer.HorizontalAxis != null && ChartRenderer.HorizontalAxis.Axis.AxisTextboxPosition == pos)
            {
                if (index == 0)
                {
                    return ChartRenderer.HorizontalAxis;
                }
                else if (index == 1 && ChartRenderer.SecondHorizontalAxis != null && ChartRenderer.SecondHorizontalAxis.Axis.AxisTextboxPosition == pos)
                {
                    return ChartRenderer.SecondHorizontalAxis;
                }
            }
            else if (ChartRenderer.VerticalAxis != null && ChartRenderer.VerticalAxis.Axis.AxisTextboxPosition == pos)
            {
                if (index == 0)
                {
                    return ChartRenderer.VerticalAxis;
                }
                else if (index == 1 && ChartRenderer.SecondVerticalAxis != null && ChartRenderer.SecondVerticalAxis.Axis.AxisTextboxPosition == pos)
                {
                    return ChartRenderer.SecondVerticalAxis;
                }
            }
            else if (ChartRenderer.SecondHorizontalAxis != null && ChartRenderer.SecondHorizontalAxis.Axis.AxisTextboxPosition == pos)
            {
                if (index == 0)
                {
                    return ChartRenderer.SecondHorizontalAxis;
                }
            }
            else if (ChartRenderer.SecondVerticalAxis != null && ChartRenderer.SecondVerticalAxis.Axis.AxisTextboxPosition == pos)
            {
                if (index == 0)
                {
                    return ChartRenderer.SecondVerticalAxis;
                }
            }

            return null;
        }
        private ChartAxisRenderer GetAxisByPosition(eAxisPosition pos)
        {
            if (ChartRenderer.HorizontalAxis != null && ChartRenderer.HorizontalAxis.Axis.AxisPosition == pos)
            {
                return ChartRenderer.HorizontalAxis;
            }
            else if (ChartRenderer.VerticalAxis != null && ChartRenderer.VerticalAxis.Axis.AxisPosition == pos)
            {
                return ChartRenderer.VerticalAxis;
            }
            else if (ChartRenderer.SecondHorizontalAxis != null && ChartRenderer.SecondHorizontalAxis.Axis.AxisPosition == pos)
            {
                return ChartRenderer.SecondHorizontalAxis;
            }
            else if (ChartRenderer.SecondVerticalAxis != null && ChartRenderer.SecondVerticalAxis.Axis.AxisPosition == pos)
            {
                return ChartRenderer.SecondVerticalAxis;
            }
            return null;
        }

        public override void AppendRenderItems(List<Transform> renderItems)
        {
            //Gridlines on the plot area edge are centred on it. Excel draws them in full, so let the clip include half their width.
            Group.ClipMargin = Math.Max(GetMaxHalfBorderWidth(MajorGridlinePositions), GetMaxHalfBorderWidth(MinorGridlinePositions));
            renderItems.Add(Group);
            AddSubGroupingOfRenderItems("MinorGridLines", MinorGridlinePositions, Group);
            AddSubGroupingOfRenderItems("MajorGridLines", MajorGridlinePositions, Group);
        }

        HashSet<Transform> _itemsBeforeSeries;
        /// <summary>
        /// A group with the same position and clipping as the plot area group, for the series.
        /// Bar and column series are drawn under the axis lines and tick marks, line series over them, as in Excel.
        /// </summary>
        internal GroupRenderItem SeriesGroup { get; private set; }

        /// <summary>
        /// Creates a series group. Call after <see cref="AppendRenderItems(List{Transform})"/> and before the chart type drawers append their items.
        /// </summary>
        internal GroupRenderItem CreateSeriesGroup(string name)
        {
            _itemsBeforeSeries = new HashSet<Transform>(Group.ChildObjects);
            SeriesGroup = new GroupRenderItem(ChartRenderer.Bounds)
            {
                Name = name,
                ClipToBounds = true,
                ClipRectangle = Rectangle,
                ClipMargin = Group.ClipMargin
            };
            SeriesGroup.Left = Group.Left;
            SeriesGroup.Top = Group.Top;
            return SeriesGroup;
        }

        /// <summary>
        /// Moves the items the chart type drawers added to the plot area group into the series group.
        /// The plot area fill, border and gridlines stay in the plot area group.
        /// </summary>
        internal void MoveSeriesToSeriesGroup(IEnumerable<ChartTypeDrawer> drawers)
        {
            if (SeriesGroup == null || _itemsBeforeSeries == null) return;
            foreach (var item in Group.ChildObjects.Where(x => _itemsBeforeSeries.Contains(x) == false).ToList())
            {
                //The list is changed directly, so the item keeps its parent and local position. The series group has the same position.
                Group.ChildObjects.Remove(item);
                SeriesGroup.ChildObjects.Add(item);
            }
            //Markers on data points at the plot area edge are drawn whole, so the clip is widened by the largest marker.
            foreach (var drawer in drawers)
            {
                SeriesGroup.ClipMargin = Math.Max(SeriesGroup.ClipMargin, drawer.SeriesClipMargin);
            }
        }

        private static double GetMaxHalfBorderWidth(List<RenderItem> items)
        {
            double max = 0D;
            if (items == null) return max;
            foreach (var item in items)
            {
                var w = item.Style?.BorderWidth ?? 0D;
                if (w / 2 > max) max = w / 2;
            }
            return max;
        }

        internal void DrawSeries()
        {
            int serieCount = 0;
            foreach (var drawer in ChartTypeDrawers)
            {
                serieCount += drawer.DrawSeries(serieCount);                
            }
        }

        internal override Color? GetDefaultFillColor()
        {
            var chartId = (int)Chart.Style;

            //Support for older chartStyles
            //Pie charts are strange and do not color plot area, at id 33 and up other charts do
            if (global::OfficeOpenXml.Drawing.Renderer.Chart.ChartTypeFallback.GetRenderChartType(ChartRenderer.Chart) == eChartType.Pie && chartId < 149)
            {
                if(chartId > 100)
                {
                    chartId -= 100;
                }

                if(chartId > 40)
                {
                    return Color.Black;
                }
                else
                {
                    return Color.White;
                }
            }


            return GetDefaultFillColorForElement(ChartRenderer.Theme, ChartElement.PlotArea2d, (int)Chart.Style);
        }

        internal override Color? GetDefaultBorderColor()
        {
            return null;
        }
        internal override Color? DefaultBorderColor => null;
        internal override Color? DefaultFillColor { get => GetDefaultFillColor();  }
    }
}
