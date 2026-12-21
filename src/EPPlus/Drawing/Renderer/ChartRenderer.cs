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
using EPPlus.DrawingRenderer.Svg;
using OfficeOpenXml.Interfaces.Fonts;
using EPPlus.Export.ImageRenderer.Svg.Chart;
using EPPlusImageRenderer.RenderItems;
using EPPlusImageRenderer.Svg;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart.Defaults;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using d = OfficeOpenXml.Drawing.Renderer;
using EPPlus.Graphics;
namespace EPPlusImageRenderer
{
    internal class ChartRenderer : d.DrawingRenderer
    {
        internal Color? GetDefaultFontColor()
        {
            var chartId = (int)Chart.Style;

            if(chartId == 209)
            {
                chartId = 102;
            }

            //In modern files the styles exist at ids 101->148 
            if(chartId > 100 && chartId < 148)
            {
                
                
                chartId = chartId - 100;
            }

            //Support for old chart styles 1-48
            //Chart styles 41 -> 48 are black background with white text
            if (chartId >= 0 && chartId < 41)
            {
                return Color.Black;
            }
            else if(chartId >= 41 && chartId < 49)
            {
                return Color.White;
            }

            //We only get here if the node is null or empty
            var themedLine = ChartDrawingObject.GetThemedLine(Theme, ChartElement.MajorGridLines, (int)Chart.Style, false, out Color? lineColor);
            ////Kept here in case needed in future for effect etc.
            //var themedLine = GetThemedLine(ChartElement.ChartArea, (int)Chart.Style, out Color? lineCol);
            return lineColor;
        }

        // From the docs: 'The default font color is the same as the Axis & Major Gridlines Line Color'
        internal Color? InbuiltStyleFontColor => GetDefaultFontColor();

        public ChartRenderer(ExcelChart chart, SvgRenderOptions options)
            : base(chart, options)
        {
            SetChartArea(options);

            if (chart.HasTitle && chart.Series.Count > 0)
            {
                Title = new ChartTitleRenderer(this, (ExcelChartTitleStandard)chart.Title, "Chart Title");
            }
            else
            {
                Title = null;
            }

            //We need to create the plotarea before the legend and axes, as the trendlines can affect the value axis and should be rendererd in the legend.
            Plotarea = new ChartPlotareaRenderer(this)
            {
                ChartTypeDrawers = ChartTypeDrawer.Create(this)
            };
            
            if (chart.HasLegend)
            {
                Legend = new ChartLegendRenderer(this);
            }
            else
            {
                Legend = null;
            }

            if (RenderAxes.Length != 0)
            {
                HorizontalAxis = GetAxis(false);
                VerticalAxis = GetAxis(true);
            }

            if (RenderAxes.Length > 2)
            {
                SecondVerticalAxis = GetAxis(true, 2);
                SecondHorizontalAxis = GetAxis(false, 2);
            }

            if (HasDataTable)
            {
                DataTable = new ChartDataTableRenderer(this);
            }

            Plotarea.SetPlotAreaRectangle();
            for (int pass = 0; pass < 3; pass++)
            {
                var prevWidth = Plotarea.Rectangle.Width;
                var prevHeight = Plotarea.Rectangle.Height;

                //The horizontal axis first, so a vertical value axis can use the category levels the horizontal axis keeps (see GetMultiLevelExtraLength).
                HorizontalAxis?.UpdateValueScale();
                VerticalAxis?.UpdateValueScale();
                SecondHorizontalAxis?.UpdateValueScale();
                SecondVerticalAxis?.UpdateValueScale();

                Plotarea.SetPlotAreaRectangle();

                if (Math.Abs(prevWidth - Plotarea.Rectangle.Width) < 0.5 &&
                    Math.Abs(prevHeight - Plotarea.Rectangle.Height) < 0.5)
                {
                    break;
                }
            }
                
            //As we need the plotarea dimensions to calculate the axis positions we need to set the axis positions after creating the plotarea.
            SetAxisPositionsFromPlotarea();

            //Plotarea.SetPlotAreaRectangle();

            Plotarea.DrawSeries();
            
            //Append all renderitems after everything has been created and positioned, to ensure the correct z-ordering.
            AppendItems();
        }
        private void SetAxisPositionsFromPlotarea() 
        {
            if (VerticalAxis != null)
            {
                PlaceVerticalAxis(VerticalAxis, false);
            }

            if (HorizontalAxis != null)
            {
                PlaceHorizontalAxis(HorizontalAxis, false);
            }

            HorizontalAxis?.AddTickmarksAndValues(DefItems);
            VerticalAxis?.AddTickmarksAndValues(DefItems);

            if (SecondVerticalAxis != null)
            {
                PlaceVerticalAxis(SecondVerticalAxis, true);
                SecondVerticalAxis.AddTickmarksAndValues(DefItems);
            }   

            if (SecondHorizontalAxis != null)
            {
                PlaceHorizontalAxis(SecondHorizontalAxis, true);
                SecondHorizontalAxis.AddTickmarksAndValues(DefItems);
            }

            HorizontalAxis?.CalculateWidthHeightFromContent();
            VerticalAxis?.CalculateWidthHeightFromContent();
            SecondVerticalAxis?.CalculateWidthHeightFromContent();
            SecondHorizontalAxis?.CalculateWidthHeightFromContent();

            PlaceHorizontalAxisTitle(HorizontalAxis);
            PlaceHorizontalAxisTitle(SecondHorizontalAxis);
            PlaceVerticalAxisTitle(VerticalAxis);
            PlaceVerticalAxisTitle(SecondVerticalAxis);
        }
        private void PlaceDisplayUnitTitle(ChartAxisRenderer axis)
        {
            var ax = axis.Axis;
            if (ax.IsVertical)
            {
                if(ax.ActualAxisPosition==eAxisPosition.Right)
                {
                    axis.DisplayUnitTitle.TextBox.Left = Plotarea.Rectangle.Right + axis.RightMargin;
                }
                else
                {
                    axis.DisplayUnitTitle.TextBox.Left = axis.Line.GlobalLeft - axis.DisplayUnitTitle.TextBox.RotatedWidth - axis.LeftMargin;
                }
                axis.DisplayUnitTitle.TextBox.Top = Plotarea.Group.Top + axis.DisplayUnitTitle.TextBox.RotatedHeight;
            }
            else
            {
                if(ax.ActualAxisPosition==eAxisPosition.Top)
                {
                    axis.DisplayUnitTitle.TextBox.Top = Plotarea.Rectangle.Top + axis.DisplayUnitTitle.TextBox.RotatedWidth - axis.TopMargin;
                }
                else
                {
                    axis.DisplayUnitTitle.TextBox.Left = axis.Line.GlobalLeft + axis.BottomMargin;
                }
                axis.DisplayUnitTitle.TextBox.Top = Plotarea.Group.Top + axis.DisplayUnitTitle.TextBox.RotatedHeight;
            }
        }

        private void PlaceHorizontalAxis(ChartAxisRenderer horizontalAxis, bool isSecondary)
        {
            var ax = horizontalAxis.Axis;
            var axisPos = ax.ActualAxisPosition;
            if (horizontalAxis.Axis.Deleted == false && horizontalAxis.Rectangle != null)
            {
                horizontalAxis.Rectangle.Width = Plotarea.Rectangle.Width;
                horizontalAxis.Rectangle.Left = Plotarea.Group.Left;
                horizontalAxis.Line?.X1 = (float)0;
                horizontalAxis.Line?.X2 = (float)Plotarea.Rectangle.Width;

                if (horizontalAxis.Line != null)
                {
                    if (ax.CrossesAt.HasValue)
                    {
                        double axisY;
                        var cv = ax.CrossesAt.Value;
                        if (isSecondary)
                        {
                            axisY = SecondVerticalAxis.GetAxisPosition(cv);
                        }
                        else
                        {
                            axisY = VerticalAxis.GetAxisPosition(cv);
                        }
                        horizontalAxis.Line.Y1 = horizontalAxis.Line.Y2 = axisY;
                    }
                    else
                    {
                        double pos;
                        if (horizontalAxis.Axis.Crosses == eCrosses.AutoZero)
                        {
                            if(VerticalAxis.Min < 0)
                            {
                                pos = VerticalAxis.GetAxisPosition(0);
                            }
                            else
                            {
                                if (axisPos == eAxisPosition.Bottom)
                                {
                                    pos = Plotarea.Rectangle.Height;
                                }
                                else
                                {
                                    pos = 0;
                                }
                            }
                        }
                        else if (axisPos == eAxisPosition.Bottom)
                        {
                            pos = Plotarea.Rectangle.Height;
                        }
                        else
                        {
                            pos=0;
                            horizontalAxis.AdjustPosBySize = true;
                        }
                        horizontalAxis.Line.Y1 = horizontalAxis.Line.Y2 = pos;                    
                    }
                }

                switch (ax.LabelPosition)
                {
                    case eTickLabelPosition.NextTo:
                        if(VerticalAxis.Line != null && horizontalAxis.Line.Y1==0) //Top
                        {
                            if (axisPos == eAxisPosition.Top)
                            {
                                horizontalAxis.Rectangle.Top = Plotarea.Group.GlobalTop - horizontalAxis.Rectangle.Height;

                            }
                            else
                            {
                                horizontalAxis.Rectangle.Top = Plotarea.Group.GlobalTop;
                            }
                        }
                        else
                        {
                            horizontalAxis.Rectangle.Top = Plotarea.Group.GlobalTop;
                            if (horizontalAxis.Line != null)
                            {
                                horizontalAxis.Rectangle.Top = Plotarea.Group.GlobalTop + horizontalAxis.Line.Y1;
                            }
                        }
                        break;
                    case eTickLabelPosition.Low:
                        //if (ax.AxisPosition == eAxisPosition.Bottom)
                        //{
                        //    horizontalAxis.Rectangle.Top = Plotarea.Group.GlobalTop;
                        //    horizontalAxis.AdjustPosBySize = true;
                        //}
                        //else
                        //{
                            horizontalAxis.Rectangle.Top = Plotarea.Group.GlobalTop + Plotarea.Rectangle.Height;
                            horizontalAxis.AdjustPosBySize = false;
                        //}
                        break;
                    case eTickLabelPosition.High:
                        //if (ax.AxisPosition == eAxisPosition.Bottom)
                        //{
                            horizontalAxis.Rectangle.Top = Plotarea.Group.GlobalTop - horizontalAxis.Rectangle.Height;
                            horizontalAxis.AdjustPosBySize = true;
                        //}
                        //else
                        //{
                        //    horizontalAxis.Rectangle.Top = Plotarea.Group.GlobalBottom;
                        //    horizontalAxis.AdjustPosBySize = false;
                        //}
                        break;
                }
            }
        }

        private void PlaceHorizontalAxisTitle(ChartAxisRenderer horizontalAxis)
        {
            if(horizontalAxis == null)
            {
                return;
            }
            if (horizontalAxis.Title != null)
            {
                horizontalAxis.Title.Rectangle.Height = ChartArea.Rectangle.Height / 4;
                horizontalAxis.Title.Rectangle.Width = horizontalAxis.Rectangle?.Width ?? Plotarea.Rectangle.Width;

                var tb = horizontalAxis.Title.TextBox;
                var actualHeight = tb.RotatedHeight;
                double top;
                if (horizontalAxis.Axis.AxisPosition == eAxisPosition.Top)
                {
                    top = GetTopAxisTitlePos() - actualHeight - 1.5;
                }
                else if (horizontalAxis.Title.Overlay)
                {
                    //No space is kept for an overlay title, so it is drawn over the axis labels and ends where a title with space would end.
                    top = GetBottomAxisTitlePos() + 1.5 - actualHeight;
                }
                else
                {
                    top = GetBottomAxisTitlePos() + 1.5;
                    top = GetBottomAxisTitlePos() + 1.5;
                }
                var left = Plotarea.Group.Left + (Plotarea.Rectangle.Width / 2) - (tb.RotatedWidth / 2);

                //The textbox is rotated around its top left corner, so move it by the offset of its rotated bounds.
                GetRotatedBoundsOffset(tb.Width, tb.Height, tb.Rotation, out double offsetX, out double offsetY);
                tb.Left = left - offsetX;
                tb.Top = top - offsetY;
            }

            if(horizontalAxis.DisplayUnitTitle!=null)
            {
                PlaceDisplayUnitTitle(horizontalAxis);
            }
        }
        private void PlaceVerticalAxis(ChartAxisRenderer verticalAxis, bool isSecondary)
        {
            if (verticalAxis.Axis.Deleted == false && verticalAxis.Rectangle != null)
            {
                verticalAxis.Rectangle.Top = Plotarea.Group.Top;
                verticalAxis.Rectangle.Height = Plotarea.Rectangle.Height;
                verticalAxis.Line?.Y1 = (float)0;
                verticalAxis.Line?.Y2 = (float)verticalAxis.Rectangle.Height;
                var axisPos = verticalAxis.Axis.ActualAxisPosition;
                var ax = verticalAxis.Axis;
                if (ax.CrossesAt.HasValue)
                {
                    double axisX;
                    ChartAxisRenderer axis;
                    if (isSecondary)
                    {
                        axis = SecondHorizontalAxis;
                    }
                    else
                    {
                        axis = HorizontalAxis;
                    }
                    var v = axis.GetAdjustedCrossesAt();
                    if(v<=axis.Min)
                    {
                        axisX = 0;
                    }
                    else if(v>=axis.Max)
                    {
                        axisX = Plotarea.Rectangle.Right;
                    }
                    else
                    {
                        if (verticalAxis.CrossingAxis.AutoAxisType==eAxisType.Cat)
                        {
                            var div = verticalAxis.CrossingAxis.MajorUnit / 2D; //Axis position is centered, but the axis should be at the tickmark.
                            axisX = axis.GetPositionInPlotarea(v - div);
                        }
                        else
                        {
                            axisX = axis.GetPositionInPlotarea(v);
                        }
                    }

                    verticalAxis.Line.X1 = verticalAxis.Line.X2 = axisX;
                }
                else
                {
                    if (axisPos == eAxisPosition.Right)
                    {
                        verticalAxis.Line.X1 = verticalAxis.Line.X2 = Plotarea.Rectangle.Width;
                    }
                    else
                    {
                        if(verticalAxis.Line != null)
                        {
                            verticalAxis.Line.X1 = verticalAxis.Line.X2 = 0;
                        }
                        verticalAxis.AdjustPosBySize = true;
                    }
                }
                switch(verticalAxis.Axis.LabelPosition)
                {
                    case eTickLabelPosition.NextTo:
                        if(ax.CrossesAt.HasValue==false)
                        {
                            if(VerticalAxis.Line != null)
                            {
                                if (verticalAxis.Line.X1 == 0)
                                {
                                    if(verticalAxis.CrossingAxis.Axis.AxisType==eAxisType.Val)
                                    {
                                        switch(verticalAxis.Axis.Crosses)
                                        {
                                            case eCrosses.Min:
                                                verticalAxis.Line.X1 = verticalAxis.Line.X2 = verticalAxis.CrossingAxis.GetPositionInPlotarea(verticalAxis.CrossingAxis.Min);
                                                break;
                                            case eCrosses.Max:
                                                verticalAxis.Line.X1 = verticalAxis.Line.X2 = verticalAxis.CrossingAxis.GetPositionInPlotarea(verticalAxis.CrossingAxis.Max);
                                                break;
                                            default: //auto zero
                                                verticalAxis.Line.X1 = verticalAxis.Line.X2 = verticalAxis.CrossingAxis.GetPositionInPlotarea(Math.Min(Math.Max(verticalAxis.CrossingAxis.Min, 0), verticalAxis.CrossingAxis.Max));
                                                break;
                                        }
                                        verticalAxis.Rectangle.Left = Plotarea.Group.GlobalLeft + verticalAxis.Line.X1;
                                    }
                                    else
                                    {
                                        verticalAxis.Rectangle.Left = Plotarea.Group.GlobalLeft;
                                    }
                                }
                                else
                                {
                                    verticalAxis.Rectangle.Left = Plotarea.Rectangle.GlobalRight;
                                }
                            }
                            else
                            {
                                verticalAxis.Rectangle.Left = Plotarea.Rectangle.GlobalRight;
                            }
                        }
                        else if(Plotarea.Rectangle.GlobalRight >= Plotarea.Group.GlobalLeft + verticalAxis.Line.X1)
                        {
                            verticalAxis.Rectangle.Left = Plotarea.Group.GlobalLeft + verticalAxis.Line.X1 - verticalAxis.Rectangle.Width;
                        }
                        else
                        {
                            verticalAxis.Rectangle.Left = verticalAxis.Line.X1-verticalAxis.Rectangle.GlobalLeft;
                        }
                        break;
                    case eTickLabelPosition.Low:
                        if (axisPos == eAxisPosition.Left)
                        {
                            verticalAxis.Rectangle.Left = Plotarea.Group.GlobalLeft + Plotarea.Rectangle.Width;
                            verticalAxis.AdjustPosBySize = false;
                        }
                        else
                        {
                            verticalAxis.Rectangle.Left = Plotarea.Group.GlobalLeft;
                            verticalAxis.AdjustPosBySize = true;
                        }
                        break;
                    case eTickLabelPosition.High:
                        if (axisPos == eAxisPosition.Left)
                        {
                            verticalAxis.Rectangle.Left = Plotarea.Group.GlobalLeft + Plotarea.Rectangle.Width;
                            verticalAxis.AdjustPosBySize = false;
                        }
                        else
                        {
                            verticalAxis.Rectangle.Left = Plotarea.Group.GlobalLeft;
                            verticalAxis.AdjustPosBySize = true;
                        }
                        break;
                }
            }

            //PlaceVerticalAxisTitle(verticalAxis);
        }

        /// <summary>
        /// The top left corner of a box rotated around its own top left corner, relative to that corner.
        /// </summary>
        private static void GetRotatedBoundsOffset(double width, double height, double rotation, out double offsetX, out double offsetY)
        {
            var rad = MathHelper.Radians(rotation);
            var cos = Math.Cos(rad);
            var sin = Math.Sin(rad);
            offsetX = Math.Min(Math.Min(0, width * cos), Math.Min(-height * sin, width * cos - height * sin));
            offsetY = Math.Min(Math.Min(0, width * sin), Math.Min(height * cos, width * sin + height * cos));
        }

        private void PlaceVerticalAxisTitle(ChartAxisRenderer verticalAxis)
        {
            if (verticalAxis == null) return;
            if (verticalAxis.Title != null)
            {
                var rot = verticalAxis.Title.TextBox.Rotation < 0 ? 360 + verticalAxis.Title.TextBox.Rotation : verticalAxis.Title.TextBox.Rotation;
                rot %= 360;
                var sinRot = Math.Abs(Math.Sin(MathHelper.Radians(rot)));
                var cosRot = Math.Abs(Math.Cos(MathHelper.Radians(rot)));

                if(rot >= 0 && rot < 180)
                {
                    //verticalAxis.Title.TextBox.Top = Plotarea.Group.Top + (Plotarea.Rectangle.Height / 2) - ((verticalAxis.Title.TextBox.Height * cosRot + verticalAxis.Title.TextBox.Width * sinRot) / 2);
                    verticalAxis.Title.TextBox.Top = Plotarea.Group.Top + (Plotarea.Rectangle.Height / 2) - ((verticalAxis.Title.TextBox.BoxHeight * cosRot + verticalAxis.Title.TextBox.BoxWidth * sinRot) / 2);
                }
                else
                {
                    verticalAxis.Title.TextBox.Top = Plotarea.Group.Top + (Plotarea.Rectangle.Height / 2) + ((verticalAxis.Title.TextBox.BoxHeight * cosRot + verticalAxis.Title.TextBox.BoxWidth * sinRot) / 2);
                }

                if (verticalAxis.Axis.AxisPosition == eAxisPosition.Left)
                {
                    verticalAxis.Title.TextBox.Left = GetLeftAxisTitlePos() - verticalAxis.Title.TextBox.RotatedWidth - 1.5;
                }
                else
                {
                    verticalAxis.Title.TextBox.Left = GetRightAxisTitlePos() + 1.5;
                }
            }

            if (verticalAxis.DisplayUnitTitle != null)
            {
                PlaceDisplayUnitTitle(verticalAxis);
            }
        }

        private double GetLeftAxisTitlePos()
        {
            if(VerticalAxis==null)
            {
                if(SecondVerticalAxis==null)
                {
                    return Plotarea.Rectangle.Left;
                }
                else
                {
                    return Math.Min(Plotarea.Rectangle.GlobalLeft, SecondVerticalAxis.Rectangle.Left);
                }
            }
            else
            {
                if (SecondVerticalAxis == null)
                {
                    return Math.Min(Plotarea.Rectangle.GlobalLeft, VerticalAxis.Rectangle.Left);
                }
                else
                {
                    return Math.Min(Plotarea.Rectangle.GlobalLeft, Math.Min(SecondVerticalAxis.Rectangle.Left, VerticalAxis.Rectangle.Left));
                }
            }
        }
        private double GetRightAxisTitlePos()
        {
            if (VerticalAxis == null)
            {
                if (SecondVerticalAxis == null)
                {
                    return Plotarea.Rectangle.GlobalRight;
                }
                else
                {
                    return Math.Max(Plotarea.Rectangle.GlobalRight, SecondVerticalAxis.Rectangle.Right);
                }
            }
            else
            {
                if (SecondVerticalAxis == null)
                {
                    return Math.Max(Plotarea.Rectangle.GlobalRight, VerticalAxis.Rectangle.Right);
                }
                else
                {
                    return Math.Max(Plotarea.Rectangle.GlobalRight, Math.Max(SecondVerticalAxis.Rectangle.Right, VerticalAxis.Rectangle.Right));
                }
            }
        }
        private double GetTopAxisTitlePos()
        {
            if (HorizontalAxis == null)
            {
                if (SecondHorizontalAxis == null)
                {
                    return Plotarea.Rectangle.GlobalTop;
                }
                else
                {
                    return Math.Min(Plotarea.Rectangle.GlobalTop, SecondHorizontalAxis.Rectangle.Top);
                }
            }
            else
            {
                if (SecondHorizontalAxis == null)
                {
                    return Math.Min(Plotarea.Rectangle.GlobalTop, HorizontalAxis.Rectangle.Top);
                }
                else
                {
                    return Math.Min(Plotarea.Rectangle.GlobalTop, Math.Min(SecondHorizontalAxis.Rectangle.Top, HorizontalAxis.Rectangle.Top));
                }
            }
        }
        private double GetBottomAxisTitlePos()
        {
            if (HorizontalAxis == null)
            {
                if (SecondHorizontalAxis == null)
                {
                    return Plotarea.Rectangle.Bottom;
                }
                else
                {
                    return Math.Max(Plotarea.Rectangle.GlobalBottom, SecondHorizontalAxis.Rectangle.Bottom);
                }
            }
            else
            {
                if (SecondHorizontalAxis == null)
                {
                    return Math.Max(Plotarea.Rectangle.GlobalBottom, HorizontalAxis.Rectangle.GlobalBottom);
                }
                else
                {
                    return Math.Max(Plotarea.Rectangle.GlobalBottom, Math.Max(SecondHorizontalAxis.Rectangle.Bottom, HorizontalAxis.Rectangle.Bottom));
                }
            }
        }

        private void SetChartArea(SvgRenderOptions options)
        {
            var item = new ChartAreaRenderer(this, options);
            item.Rectangle.Width = Bounds.Width;
            item.Rectangle.Height = Bounds.Height;            
            item.Rectangle.Style.SetDrawingPropertiesFill(Theme, Chart.Fill, Chart.StyleManager.Style?.ChartArea.FillReference.Color, UserSpaceSettings.UserSpaceOnUse_Global, item.GetDefaultFillColor());
            item.Rectangle.Name = "ChartArea";
            var borderstyle = Theme.FormatScheme.BorderStyle[0];

            //First check
            //1. Chart.Border (make sure to note the chart style ID
            //2. Chart.StyleManager.ChartArea.BorderReference
            //3. Theme.FormatScheme.BorderStyle[0] for subtle, [1] Moderate [2] Intense
            //4. If none of these contain even an empty node for the relevant property, Fallback to hardcoded documentation defaults 

            //Starting with: 1.1. noFill 1.2. solidFill (color = schemeColor (bg1)) 1.3. gradFill (gsList(black, white), shade(lin), flip = none, rotWithShape = true ) etc.

            //Note that a NoFill node for Charts means Transparent and that no nodes at all become bg1 as shown above

            var styleType = Chart.Style;

            var reference = Chart.StyleManager.Style?.ChartArea.BorderReference;

            //var chartStyleId = Chart.StyleManager.Style.Id;

            item.Rectangle.Style.SetDrawingPropertiesBorder(
                Theme,
                Chart.Border,
                reference?.Color,
                true/*Chart.Border.Fill.Style != eFillStyle.NoFill*/,
                () => item.GetDefaultBorderColor(), ChartDrawingObject.IsLegacyLightStyle((int)Chart.Style) ? 1d : 0.75d);   //Without c:style, and with the legacy styles 1-40, Excel draws the default chart area border 1 pt wide.

            //Without a roundedCorners element Excel draws rounded corners (the RoundedCorners property returns false).
            var roundedCorners = Chart.RoundedCorners || (Chart is ExcelChartStandard standardChart && standardChart.HasRoundedCornersElement == false);
            item.Rectangle.RoundedCornerRadius = roundedCorners ? 9 : 0;
            //The shadow, glow, inner shadow and other effects of the chart area (c:chartSpace/c:spPr/a:effectLst).
            var effect = Chart.Effect;
            if (effect != null)
            {
                item.Rectangle.Style.SetDrawingPropertiesEffects(Theme, effect);
            }
            item.AppendRenderItems(RenderItems);
            item.SetMargins(Chart.TextBody);
            ChartArea = item;
        }

        ExcelChartAxis[] _renderAxes;
        /// <summary>
        /// The axes to render. The series axis (c:serAx) of a 3D chart gives the depth, which is not drawn when the chart is rendered as 2D.
        /// The legend shows the series names instead.
        /// </summary>
        private ExcelChartAxis[] RenderAxes
        {
            get
            {
                if (_renderAxes == null)
                {
                    _renderAxes = Chart.Axis.Where(x => x.AxisType != eAxisType.Serie).ToArray();
                }
                return _renderAxes;
            }
        }

        private ChartAxisRenderer GetAxis(bool vertical, int offset = 0)
        {
            var axis = (ExcelChartAxisStandard)RenderAxes[offset];
            if (axis.IsVertical == vertical)
            {
                return new ChartAxisRenderer(this, axis);
            }
            else if (RenderAxes.Length > offset + 1)
            {
                axis = (ExcelChartAxisStandard)RenderAxes[offset + 1];
                return new ChartAxisRenderer(this, axis);
            }
            return null;
        }

        public ExcelChart Chart 
        { 
            get =>(ExcelChart)Drawing;  
        }
        internal ChartDrawingObjectWithBackground ChartArea { get; set; }
        internal ChartLegendRenderer Legend { get; set; }
        internal ChartTitleRenderer Title { get; set; }
        internal ChartPlotareaRenderer Plotarea { get; set; }
        internal ChartAxisRenderer VerticalAxis { get; set; }
        internal ChartAxisRenderer HorizontalAxis { get; set; }
        internal ChartAxisRenderer SecondVerticalAxis { get; set; }
        internal ChartAxisRenderer SecondHorizontalAxis { get; set; }
        
        internal List<RenderItem> DefItems { get; } = new List<RenderItem>();
        public bool HasDataTable { get => Chart.PlotArea.DataTable != null;  }
        public ChartDataTableRenderer DataTable { get; private set; }

        internal void AddDefs(RenderItem item)
        {
            DefItems.Add(item);
        }
        public bool AppendItems()
        {
            Plotarea?.AppendRenderItems(RenderItems);

            //Excel draws bar and column series under the axis lines and tick marks, and line series (with up-down bars) over them.
            //Data labels are drawn after all series and axis lines.
            var dataLabelItems = new List<Transform>();
            AppendSeries(Plotarea?.ChartTypeDrawers?.Where(x => x.DrawSeriesOverAxes == false).ToList(), "PlotArea_Series", dataLabelItems);

            HorizontalAxis?.AppendRenderItems(RenderItems);
            VerticalAxis?.AppendRenderItems(RenderItems);
            SecondHorizontalAxis?.AppendRenderItems(RenderItems);
            SecondVerticalAxis?.AppendRenderItems(RenderItems);

            AppendSeries(Plotarea?.ChartTypeDrawers?.Where(x => x.DrawSeriesOverAxes).ToList(), "PlotArea_SeriesOverAxes", dataLabelItems);
            RenderItems.AddRange(dataLabelItems);

            HorizontalAxis?.Textboxes?.AppendRenderItems(RenderItems);
            VerticalAxis?.Textboxes?.AppendRenderItems(RenderItems);
            SecondHorizontalAxis?.Textboxes?.AppendRenderItems(RenderItems);
            SecondVerticalAxis?.Textboxes?.AppendRenderItems(RenderItems);

            DataTable?.AppendRenderItems(RenderItems);
            Title?.AppendRenderItems(RenderItems);
            Legend?.AppendRenderItems(RenderItems);

            RenderItems.AddRange(DebugRenderItems);

            return true;
        }
        private void AppendSeries(List<ChartTypeDrawer> drawers, string groupName, List<Transform> dataLabelItems)
        {
            if (Plotarea == null || drawers == null || drawers.Count == 0) return;
            RenderItems.Add(Plotarea.CreateSeriesGroup(groupName));
            foreach (var drawer in drawers)
            {
                //The drawers add the series to the plot area group and the data labels to the list.
                drawer.AppendRenderItems(dataLabelItems);
            }
            Plotarea.MoveSeriesToSeriesGroup(drawers);
        }
        internal double GetPlotAreaTop()
        {
            var margin = 14D;
            if (Legend != null && Chart.Legend.Position == eLegendPosition.Top)
            {
                return Legend.LayoutRectangle.Bottom + margin;
            }
            else if (Title != null)
            {
                return Title.TextBox.Height + margin; //The title's height, turned if its text is (InnerRotation).
            }
            else
            {
                return margin;
            }

        }

        internal int GetMaxSerieCount()
        {
            var count = 0;
            foreach(var s in Chart.Series)
            {
                var c = s.SeriesCount(true);
                if(c > count)
                {
                    count = c;
                }
            }
            return count;
        }
        internal double _trendLineBackwardMax = double.NaN;
        internal double _trendLineForwardMax = double.NaN;
        public double TrendLineBackward
        {
            get
            {
                if (double.IsNaN(_trendLineBackwardMax))
                { 
                    UpdateTrendlineForwardBackwardMax();
                }
                return _trendLineBackwardMax;
            }
        }
        public double TrendLineForward
        {
            get
            {
                if (double.IsNaN(_trendLineForwardMax))
                {
                    UpdateTrendlineForwardBackwardMax();
                }
                return _trendLineForwardMax;
            }
        }

        private void UpdateTrendlineForwardBackwardMax()
        {
            _trendLineBackwardMax = 0;
            _trendLineForwardMax = 0;
            foreach (var ct in Chart.PlotArea.ChartTypes)
            {
                if (ct is ExcelChartStandard cts)
                {
                    foreach (var s in (cts.Series))
                    {
                        foreach (var tl in s.TrendLines)
                        {
                            if(!double.IsNaN(tl.Backward)) _trendLineBackwardMax = Math.Max(_trendLineBackwardMax, tl.Backward);
                            if (!double.IsNaN(tl.Forward))  _trendLineForwardMax = Math.Max(_trendLineForwardMax, tl.Forward);
                        }
                    }
                }
            }
        }
    }
}
