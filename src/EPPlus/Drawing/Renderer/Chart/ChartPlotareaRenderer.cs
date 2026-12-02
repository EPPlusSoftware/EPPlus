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
            TopMargin = BottomMargin = LeftMargin = RightMargin = 10.5;     //14px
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
                ChartRenderer.Legend.Rectangle.Top = Group.Top + rect.Height / 2 - ChartRenderer.Legend.Rectangle.Height / 2;
            }

            rect.Style.SetDrawingPropertiesFill(ChartRenderer.Theme, _pa.Fill, ChartRenderer.Chart.StyleManager.Style?.PlotArea.FillReference.Color, UserSpaceSettings.ObjectBoundingBox, DefaultFillColor);
            rect.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, _pa.Border, ChartRenderer.Chart.StyleManager.Style?.PlotArea.BorderReference.Color, _pa.Border.Fill.Style != eFillStyle.NoFill, GetDefaultBorderColor, 0.75);
            Rectangle = rect;
            Rectangle.Name = "PlotArea_Rectangle";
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
            if (bottomAxis!=null && bottomAxis.Axis.LabelPosition != eTickLabelPosition.None)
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
                vaHeight += ChartRenderer.Legend.Rectangle.Height + ChartRenderer.Legend.TopMargin;
            }
            if(ChartRenderer.HasDataTable)
            {
                vaHeight += ChartRenderer.DataTable.Rectangle.Height + ChartRenderer.DataTable.TopMargin;
            }
            return ChartRenderer.Bounds.Height - rect.GlobalTop - vaHeight - BottomMargin;
        }

        internal double GetPlotAreaWidth(RectRenderItem rect)
        {
            var rightActualAxis = GetAxisActualByPosition(eActualAxisPosition.Right, 0);
            var rightSecondAxis = GetAxisActualByPosition(eActualAxisPosition.Right, 1);
            var lp = ChartRenderer.Chart.Legend?.Position;
            var right = ((lp == eLegendPosition.Right || lp == eLegendPosition.TopRight) && ChartRenderer.Legend != null && ChartRenderer.Legend.Overlay==false ?
                        ChartRenderer.ChartArea.Rectangle.Width - ChartRenderer.Legend.Rectangle.Width - RightMargin :
                        ChartRenderer.ChartArea.Rectangle.Width - RightMargin);

            var leftAxis = GetAxisActualByPosition(eActualAxisPosition.Left, 0);
            var leftSecondAxis = GetAxisActualByPosition(eActualAxisPosition.Left, 1);
            var left = (leftAxis?.Rectangle?.Width ?? 0D) + ((leftAxis?.Title?.Rectangle?.RotatedWidth ?? 0D) + (leftAxis?.Title?.LeftMargin ?? 0D)) + LeftMargin +
                       (leftSecondAxis?.Rectangle?.Width ?? 0D) + ((leftSecondAxis?.Title?.Rectangle?.RotatedWidth ?? 0D) + (leftSecondAxis?.Title?.LeftMargin ?? 0D)) +
                       (leftAxis?.DisplayUnitTitle?.TextBox.GetActualWidth() ?? 0D); 
            if(lp==eLegendPosition.Left)
            {
                left += ChartRenderer.Legend.Rectangle.Width;
            }
            double rightAxisWidth;
            if (rightActualAxis == null)
            {
                var rightAxis = GetAxisByPosition(eAxisPosition.Right);
                if (rightAxis == null)
                {
                    rightAxisWidth = (rightSecondAxis?.Rectangle?.Width ?? 0D);
                }
                else
                {
                    rightAxisWidth = (rightAxis.Title?.TextBox.GetActualWidth() ?? 0D) + (rightAxis.DisplayUnitTitle?.TextBox.GetActualWidth() ?? 0D) + (rightSecondAxis?.Rectangle?.Width ?? 0D);
                }
            }
            else
            {
                rightAxisWidth = (rightActualAxis.Title?.TextBox.GetActualWidth() ?? 0D);
                rightAxisWidth += (rightActualAxis.DisplayUnitTitle?.TextBox.GetActualWidth() ?? 0D);
                rightAxisWidth += (rightActualAxis.Rectangle?.Width + rightActualAxis?.RightMargin ?? 0D);
                rightAxisWidth += (rightSecondAxis?.Rectangle?.Width + rightSecondAxis?.RightMargin ?? 0D);
            }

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
            return right - rightAxisWidth - left;
        }
        private double GetPlotAreaLeft()
        {
            var left = LeftMargin;
            var legend = ChartRenderer.Chart.Legend;
            if (legend?.Position == eLegendPosition.Left && legend.Overlay == false)
            {
                left += ChartRenderer.Legend.Rectangle.Width + ChartRenderer.Legend.RightMargin;
            }

            var leftAxis = GetAxisActualByPosition(eActualAxisPosition.Left, 0);
            var leftSecondAxis = GetAxisActualByPosition(eActualAxisPosition.Left,1);
            if (leftAxis == null)
            {
                leftAxis = GetAxisByPosition(eAxisPosition.Left);
                left += leftAxis?.Title?.TextBox.WidthRotated ?? 0D;
            }
            else
            {
                if (leftAxis.Title!=null && leftAxis.Title.Overlay==false)
                {
                    left += leftAxis.Title.TextBox.GetActualWidth();
                }
                if (leftAxis.Rectangle != null)
                {
                    left += (leftAxis.Rectangle?.Width ?? 0) + 1.5;
                }

                if (leftAxis.DisplayUnitTitle != null)
                {
                    left += leftAxis.DisplayUnitTitle.TextBox.GetActualWidth();
                }

                if (leftSecondAxis!=null)
                {
                    left += leftSecondAxis.Rectangle.Width;
                }
                if(ChartRenderer.HasDataTable)
                {
                    var fc = ChartRenderer.DataTable.GetLegendColWidth() + LeftMargin + ChartRenderer.DataTable.RightMargin;
                    if(fc>left)
                    {
                        left = fc;
                    }
                }
            }
            return left;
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
                haHeight = (topAxis.Rectangle?.RotatedHeight ?? 0D) + (topSecondAxis?.Rectangle?.RotatedHeight ?? 0D) + (topAxis.Title?.GetHeightOverlay() ?? 0D) + (topSecondAxis?.DisplayUnitTitle?.TextBox.GetActualHeight() ?? 0D);
            }

            return (Chart.Legend?.Position == eLegendPosition.Top ? ChartRenderer.Legend.GetBottomOverlay(0) : ChartRenderer.Title?.GetBottomOverlay(TopMargin) ?? TopMargin) + haHeight;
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
            renderItems.Add(Group);
            AddSubGroupingOfRenderItems("MinorGridLines", MinorGridlinePositions, Group);
            AddSubGroupingOfRenderItems("MajorGridLines", MajorGridlinePositions, Group);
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
            if (ChartRenderer.Chart.ChartType == eChartType.Pie && chartId < 149)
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
