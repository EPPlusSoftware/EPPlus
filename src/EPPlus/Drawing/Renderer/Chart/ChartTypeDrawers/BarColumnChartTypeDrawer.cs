using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.Export.ImageRenderer.RenderItems.SvgItem;
using EPPlus.Graphics;
using EPPlus.Graphics.Geometry;
using EPPlusImageRenderer;
using EPPlusImageRenderer.RenderItems;
using EPPlusImageRenderer.Svg;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup;
using OfficeOpenXml.Utils.EnumUtils;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;

namespace EPPlus.Export.ImageRenderer.Svg.Chart
{
    internal class BarColumnChartTypeDrawer : ChartTypeDrawer
    {
        List<List<object>> _catValues, _valValues, _origValValues;
        List<ChartSerieDataLabelRenderer> serieDataLabels = new List<ChartSerieDataLabelRenderer>();
        List<List<BoundingBox>> dataPointsPerSerie = new List<List<BoundingBox>>();
        internal override bool SupportsTrendlines => true;
        internal override bool SupportsErrorBars => true;
        internal override bool SupportsDataTable => true;

        internal BarColumnChartTypeDrawer(ChartRenderer svgChart, ExcelBarChart chartType) : base(svgChart, chartType)
        {
            _catValues = new List<List<object>>();
            _valValues = new List<List<object>>();
            _origValValues = new List<List<object>>();

            foreach (ExcelBarChartSerie serie in chartType.Series)
            {
                List<object> valValue, catValue;
                valValue = LoadSeriesValues(serie.Series, serie.NumberLiteralsY, serie.StringLiteralsY, false);
                catValue = LoadSeriesValues(serie.XSeries, serie.NumberLiteralsX, serie.StringLiteralsX, true);
                
                _catValues.Add(catValue);
                _valValues.Add(valValue);

                List<object> origList = new List<object>();
                if(valValue != null)
                {
                    for (int i = 0; i < valValue.Count; i++)
                    {
                        origList.Add(valValue[i]);
                    }
                    //Will not be summed
                    _origValValues.Add(origList);
                }
            }

            if(chartType.IsTypeStacked())
            {
                //SumSeries(_valValues);
                ExcelChartAxisStandard.CalculateStacked(_valValues, false, false);
            }
            else if (chartType.IsTypePercentStacked())
            {
                ExcelChartAxisStandard.CalculateStacked(_valValues, true, false);
            }

            CreateTrendlines(chartType, _catValues, _valValues);
            CreateErrorBars(chartType, _catValues, _valValues);            
        }

        internal override int DrawSeries(int startSerie)
        {
            var isBar = _chartType.IsTypeBar();
            var count = Math.Min(_catValues.Count, _valValues.Count);
            for (var i = 0; i < count; i++)
            {
                var serie = (ExcelBarChartSerie)_chartType.Series[i];

                var dataPoints = new List<BoundingBox>();

                //Add the bar or column.
                AddBar((ExcelBarChart)_chartType, serie, _catValues, _valValues, dataPoints, count, i, startSerie);

                dataPointsPerSerie.Add(dataPoints);

                int serCounter = 0;

                var isColumn = ((ExcelBarChart)_chartType).IsTypeColumn();

                if (serie.HasDataLabel && serie.DataLabel != null)
                {
                    var datalabel = new ChartSerieDataLabelRenderer(ChartRenderer, serie.DataLabel, ChartRenderer.Bounds, serie, _catValues[i], _origValValues[i], serCounter++);
                    serieDataLabels.Add(datalabel);

                    for (int j = 0; j < dataPoints.Count; j++)
                    {
                        //var parentHolder = dataPoints[j].Parent;

                        var globalDPBounds = dataPoints[j].GetGlobalBoundingbox();
                        //chartBaseY and the local bounds are in plot area coordinates. The base and end points use the global bounds,
                        //so both points are in the same coordinates.
                        var localDPBounds = dataPoints[j];

                        //Initialize transforms
                        Transform basePoint = new Transform();
                        Transform endPoint = new Transform();
                        basePoint.Parent = dataPoints[j];
                        endPoint.Parent = dataPoints[j];

                        if (isColumn == true)
                        {
                            var middleRight = globalDPBounds.Left + (globalDPBounds.Width / 2);

                            if (localDPBounds.Top + (localDPBounds.Height / 2) > chartBaseY)
                            {
                                //We are a negative column 
                                // ----- Base-Axis
                                //  |_| Col
                                basePoint.Position = new Vector2(middleRight, globalDPBounds.Top);
                                endPoint.Position = new Vector2(middleRight, globalDPBounds.Bottom);
                            }
                            else
                            {
                                //We are a positive column 
                                //   _
                                //  | |  Col
                                // ----- Base-Axis
                                basePoint.Position = new Vector2(middleRight, globalDPBounds.Bottom);
                                endPoint.Position = new Vector2(middleRight, globalDPBounds.Top);
                            }

                            datalabel.SetDimensions(j, basePoint, endPoint);
                        }
                        else
                        {
                            var middleHeight = globalDPBounds.Top + (globalDPBounds.Height / 2);
                            //The base is the edge of the bar nearest the axis base. For stacked bars that is where the
                            //segment starts, not the axis itself, so labels centre on their own segment.
                            if (localDPBounds.Left + (localDPBounds.Width / 2) < chartBaseY)
                            {
                                //Negative bar, extending left from the base
                                basePoint.Position = new Vector2(globalDPBounds.Left + globalDPBounds.Width, middleHeight);
                                endPoint.Position = new Vector2(globalDPBounds.Left, middleHeight);
                            }
                            else
                            {
                                basePoint.Position = new Vector2(globalDPBounds.Left, middleHeight);
                                endPoint.Position = new Vector2(globalDPBounds.Left + globalDPBounds.Width, middleHeight);
                            }

                            datalabel.SetDimensions(j, basePoint, endPoint);
                        }
                    }
                    serCounter++;
                }
            }

            foreach (var tr in Trendlines)
            {
                tr.CreateRenderCoordinatesAndDatalabel();
                tr.AppendRenderItems(SeriesRenderItems);
            }

            //Add data labels for trendlines after the trendline has been rendered, to ensure they are on top of the line.
            foreach (var tr in Trendlines)
            {
                if (tr.DataLabel != null)
                {
                    tr.DataLabel.AppendRenderItems(ChartAreaRenderItems);
                }
            }

            foreach (var dataLabel in serieDataLabels)
            {
                dataLabel.AppendRenderItems(ChartAreaRenderItems);
            }
            return _chartType.Series.Count;
        }

        double chartBaseY = double.NaN;

        private void AddBar(ExcelBarChart chartType, ExcelBarChartSerie serie, List<List<object>> catSeries, List<List<object>> valSeries, List<BoundingBox> dataPoints, int seriesCount, int position, int seriesStart)
        {
            GetAxis(chartType, out var yAxis, out var xAxis);
            ChartAxisRenderer valAx, catAx;

            var isColumn = chartType.IsTypeColumn();

            if (isColumn)
            {
                catAx = xAxis;
                valAx = yAxis;
            }
            else
            {
                catAx = yAxis;
                valAx = xAxis;
            }

            var hasErrorBars = serie.HasErrorBars();

            var catValues = catSeries[position];
            var valValues = valSeries[position];
            
            var yWidth = (isColumn ? ChartRenderer.Plotarea.Rectangle.Width : ChartRenderer.Plotarea.Rectangle.Height);
            double slotSize;
            eTimeUnit? baseUnit;
            int baseMin;
            if (catAx.IsDateAutoAxis || catAx.Axis.IsDate)
            {
                // One slot per base time unit, NOT per major unit
                var min = DateTime.FromOADate(catAx.Min);
                var max = DateTime.FromOADate(catAx.Max);
                switch (catAx.GetBaseUnit())   // c:baseTimeUnit, default = days (or as auto-detected)
                {
                    case eTimeUnit.Years:
                        slotSize = (max.Year - min.Year) + 1;
                        baseUnit = eTimeUnit.Years;
                        break;
                    case eTimeUnit.Months:
                        slotSize = (max.Year - min.Year) * 12 + (max.Month - min.Month) + 1;
                        baseUnit = eTimeUnit.Months;
                        break;
                    default: // Days
                        slotSize = Math.Floor(catAx.Max - catAx.Min) + 1;
                        baseUnit = eTimeUnit.Days;
                        break;
                }
                baseMin = ToBaseIndex(catAx.Min, baseUnit.Value);
            }
            else
            {
                if(valAx.Axis.CrossBetween==eCrossBetween.Between)
                {
                    slotSize = (catAx.Max - catAx.Min) + 1;
                }
                else
                {
                    slotSize = (catAx.Max - catAx.Min);
                }
                baseUnit = null;
                baseMin = 0;
            }
            //Gapwidth has a default value of 150% See ECMA-376 Part 1 page 4063:
            //"<xsd:complexType name="CT_GapAmount">286 <xsd:attribute name="val" type="ST_GapAmount" default="150%"/>287 </xsd:complexType>"
            var gapWidth = chartType.GapWidth == int.MinValue ? 150 : chartType.GapWidth;
            var gapPercent = gapWidth / 100D;               // Gap width between bars/columns in percent
            //A 3D chart has no c:overlap. Stacked 3D bars are drawn on top of each other, as a 2D stacked chart with 100% overlap.
            var overlap = chartType.IsType3D() && (chartType.IsTypeStacked() || chartType.IsTypePercentStacked()) ? 100 : chartType.Overlap;
            var overlapPercent = overlap / 100D;  // Overlap  between bars/columns in percent            
            var slotWidth = yWidth / slotSize;
            var clusterWidth = slotWidth * 100 / (100 + gapWidth);
            var step = 1 - overlapPercent;

            //Bar can't be displayed if it's less than one pixel wide.
            //Svg will try to do this by applying percentual transparency to one pixel.
            var minWidth = 0.75d;//0.75 points == 1 pixel
            var barWidth = Math.Max(slotWidth / (1 + (seriesCount - 1) * step + gapPercent), minWidth);
            var halfGap = (barWidth * gapPercent) / 2;

            chartBaseY = GetAxisBaseY(catAx, valAx);

            var isStacked = chartType.IsTypeStacked();
            var isStacked100 = chartType.IsTypePercentStacked();
            for (var i = 0; i < valValues.Count; i++)
            {
                double x;
                if (catValues == null || (catAx.Axis.AxisType == eAxisType.Cat && catAx.IsDateAutoAxis==false))
                {
                    if (isColumn)
                    {
                        x = (double)i;
                    }
                    else
                    {
                        //Count slots on the axis, not in this series' category range: with fewer categories than values
                        //(or a shorter series in a multi-series chart), the series count shifts every bar by one slot.
                        x = catAx.Values.Count - i - 1;
                    }
                }
                else

                {
                    if (isColumn || baseUnit.HasValue)
                    {
                        //A date axis places each value by its own date, so the value and the date must have the same index.
                        x = i < catValues.Count ? ConvertUtil.GetValueDouble(catValues[i], false, true) : 0;
                    }
                    else
                    {
                        var ix = valValues.Count - i - 1;
                        if (ix < catValues.Count)
                        {
                            x = ConvertUtil.GetValueDouble(catValues[ix], false, true);
                        }
                        else
                        {
                            x = 0;
                        }
                    }
                }

                var y = ConvertUtil.GetValueDouble(valValues[i], false, false);
                
                var rect = new RectRenderItem(ChartRenderer.Plotarea.Rectangle);
                var yPos = GetValuePosition(valAx, y);
                double xPos;
                if (isColumn)
                {
                    if(baseUnit.HasValue) //Date axis should handle month or year slots.
                    {
                        var slot = ToBaseIndex(x, baseUnit.Value) - baseMin;
                        if (catAx.Axis.Orientation == eAxisOrientation.MaxMin)
                        {
                            slot = (int)slotSize - 1 - slot;  //The first date is to the right.
                        }
                        var slotLeft = slot * slotWidth;
                        xPos = slotLeft;
                    }
                    else
                    {
                        if(catAx.Axis.Orientation == eAxisOrientation.MaxMin)
                        {
                            x++;
                        }
                        xPos = catAx.GetPositionInPlotarea(x, true);
                    }

                    if(valAx.Axis.CrossBetween==eCrossBetween.MidCat)
                    {
                        xPos += halfGap + position * barWidth * step - slotWidth / 2;
                    }
                    else
                    {
                        xPos += halfGap + position * barWidth * step;
                    }
                    rect.Left = xPos;
                    rect.Width = barWidth;
                }
                else
                {
                    if (baseUnit.HasValue) //Date axis should handle month or year slots.
                    {
                        var slot = ToBaseIndex(x, baseUnit.Value) - baseMin;
                        if (catAx.Axis.Orientation == eAxisOrientation.MinMax)
                        {
                            slot = (int)slotSize - 1 - slot;  //The vertical axis starts at the bottom, so the first date is in the bottom slot.
                        }
                        var slotLeft = slot * slotWidth;
                        xPos = slotLeft + halfGap + (seriesCount - position - 1) * barWidth * step;

                    }
                    else
                    {
                        if (catAx.Axis.Orientation == eAxisOrientation.MinMax)
                        {
                            xPos = catAx.GetPositionInPlotarea(x, true) + halfGap + (seriesCount - position - 1) * barWidth * step;
                        }
                        else
                        {
                            xPos = catAx.GetPositionInPlotarea(x, true) - halfGap - (seriesCount - position) * barWidth * step;
                        }
                    }
                    rect.Top = xPos;
                    rect.Height = barWidth;
                }

                if (position > 0 && (isStacked || isStacked100))
                {
                    //Stacked
                    var pAxisEnd = GetPrevY(y, position, valSeries, i);
                    //var pAxisEnd = ConvertUtil.GetValueDouble(pYValues[i]);
                    var yPrevPos = GetValuePosition(valAx, pAxisEnd);
                    if (isColumn)
                    {
                        if (y < 0)
                        {
                            rect.Top = yPrevPos;
                            rect.Height = yPos - yPrevPos;
                        }
                        else
                        {
                            rect.Top = yPos;
                            rect.Height = yPrevPos - yPos;
                        }
                    }
                    else
                    {
                        if (y > 0)
                        {
                            rect.Left = yPrevPos;
                            rect.Width = yPos - yPrevPos;
                        }
                        else
                        {
                            rect.Left = yPos;
                            rect.Width = yPrevPos - yPos;
                        }
                    }
                }
                else
                {
                    if (isColumn)
                    {
                        if (catAx.Axis.Crosses != eCrosses.Min && catAx.GetAdjustedCrossesAt() > y || catAx.Axis.ActualAxisPosition==eAxisPosition.Top) //Below axis
                        {
                            rect.Top = chartBaseY;
                            rect.Height = yPos - chartBaseY;
                        }
                        else
                        {
                            rect.Top = yPos;
                            rect.Height = chartBaseY - yPos;
                        }
                    }
                    else
                    {
                        if (catAx.Axis.Crosses != eCrosses.Min && catAx.GetAdjustedCrossesAt() > y || catAx.Axis.ActualAxisPosition == eAxisPosition.Right) //Below axis
                        {
                            rect.Left = yPos;
                            rect.Width = chartBaseY - yPos;
                        }
                        else
                        {
                            rect.Left = chartBaseY;
                            rect.Width = yPos - chartBaseY;
                        }
                    }
                }

                //A reversed value axis gives a negative extent. SVG does not draw a rect with a negative width or height.
                if (rect.Width < 0)
                {
                    rect.Left += rect.Width;
                    rect.Width = -rect.Width;
                }
                if (rect.Height < 0)
                {
                    rect.Top += rect.Height;
                    rect.Height = -rect.Height;
                }

                if (i >= 0 && serie.DataPoints.ContainsKey(i))
                {
                    var dp = serie.DataPoints[i];
                    SetFillDataPoint(Chart, serie, i, rect.Style, dp, Chart.StyleManager.Style?.SeriesLine, serie.DataPoints.Count);
                }
                else
                {
                    SetFillSerie(Chart, chartType, serie, seriesStart + position, i, rect.Style, serie.NumberOfItems);
                }

                SetEffects(Chart, ChartRenderer.Theme, serie, i >= 0 && serie.DataPoints.ContainsKey(i) ? serie.DataPoints[i] : null, rect.Style);

                if(serie.InvertIfNegative && y < 0)
                {
                    if(serie.HasInvertIfNegativeColor)
                    {
                        var c = serie.InvertIfNegativeColor.GetColor();
                        if(c.IsEmpty || c==Color.White)
                        {
                            rect.Style.FillColor = Color.White.ToColorString();
                            rect.Style.BorderColor = "#000000";
                            rect.Style.BorderWidth = 0.75;
                        }
                        else
                        {
                            rect.Style.FillColor = c.ToColorString();
                            rect.Style.BorderColor = null;
                            rect.Style.BorderWidth = null;
                        }
                        rect.Style.GradientFill = null;
                        rect.Style.BorderGradientFill = null;
                        rect.Style.GlowRadius = null;
                        rect.Style.FillOpacity = null;
                    }
                    else
                    {
                        rect.Style.FillColor = "#FFFFFF";
                        rect.Style.BorderColor = "#000000";
                        rect.Style.GradientFill = null;
                        rect.Style.BorderGradientFill = null;
                        rect.Style.GlowRadius = null;
                        rect.Style.FillOpacity = null;
                        rect.Style.BorderWidth = 0.75;
                    }
                }
                dataPoints.Add(rect);

                SeriesRenderItems.Add(rect);

                if (hasErrorBars)
                {
                    if(isColumn)
                    {
                        //x += barWidth / 2;
                        xPos += rect.Width / 2;
                    }
                    else
                    {
                        //y += barWidth / 2;
                        xPos += rect.Height / 2;
                    }
                    SeriesRenderItems.AddRange(ErrorBars.GetErrorBarRenderItem(i, catAx, valAx, x, y, xPos, yPos));
                }
            }
        }

        private double GetPrevY(double y, int position, List<List<object>> valSeries, int i)
        {
            var ix = position - 1;
            while(ix>=0)
            {
                double v = ConvertUtil.GetValueDouble(valSeries[ix][i]);
                if(y > 0 && y > v)
                {
                    return v;
                }
                else if(y < 0 && y > v)
                {
                    return v;
                }
                ix--;
            }
            return 0;
        }

        /// <summary>
        /// The position of a value on the value axis. A value outside the axis min and max is placed at the nearest end,
        /// so the bar is cut off at the edge of the plot area (or gets no width), as in Excel, instead of getting a NaN position.
        /// </summary>
        private static double GetValuePosition(ChartAxisRenderer valAx, double value)
        {
            if (double.IsNaN(value)) return value;
            if (value < valAx.Min) value = valAx.Min;
            else if (value > valAx.Max) value = valAx.Max;
            return valAx.GetPositionInPlotarea(value, false);
        }

        static int ToBaseIndex(double oaDate, eTimeUnit baseUnit)
        {
            var d = DateTime.FromOADate(oaDate);
            switch (baseUnit)
            {
                case eTimeUnit.Years: return d.Year;
                case eTimeUnit.Months: return d.Year * 12 + d.Month - 1;
                default: return (int)Math.Floor(oaDate);
            }
        }
        private void GetAxis(ExcelBarChart chartType, out ChartAxisRenderer yAxis, out ChartAxisRenderer xAxis)
        {
            if (chartType.UseSecondaryAxis)
            {
                yAxis = ChartRenderer.SecondVerticalAxis;
                xAxis = ChartRenderer.SecondHorizontalAxis;
                if (xAxis.Axis.Deleted && xAxis.Values == null)
                {
                    xAxis = ChartRenderer.HorizontalAxis;
                }
            }
            else
            {
                yAxis = ChartRenderer.VerticalAxis;
                xAxis = ChartRenderer.HorizontalAxis;
            }
        }

        public override void AppendRenderItems(List<Transform> renderItems)
        {
            renderItems.AddRange(ChartAreaRenderItems);
            SeriesRenderItems.ForEach(x => ChartRenderer.Plotarea.Group.AddChildItem(x));
        }
        internal override Color? DefaultFillColor => ChartRenderer.Theme.ColorScheme.Accent1.GetColor();
        internal override Color? DefaultBorderColor => null;

        internal override Color? GetDefaultFillColor()
        {
            return DefaultFillColor;
        }

        internal override Color? GetDefaultBorderColor()
        {
            return DefaultBorderColor;
        }
    }
}
