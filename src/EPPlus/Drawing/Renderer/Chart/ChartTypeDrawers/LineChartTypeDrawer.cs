using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.Export.ImageRenderer.RenderItems.SvgItem;
using EPPlus.Graphics;
using EPPlusImageRenderer;
using EPPlusImageRenderer.RenderItems;
using EPPlusImageRenderer.Svg;
using OfficeOpenXml;
using OfficeOpenXml.Core.Worksheet.Fill;
using OfficeOpenXml.DigitalSignatures;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Database;
using OfficeOpenXml.FormulaParsing.Excel.Functions.DateAndTime;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Finance;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using static OfficeOpenXml.ConditionalFormatting.ExcelConditionalFormattingConstants;

namespace EPPlus.Export.ImageRenderer.Svg.Chart
{
    internal class LineChartTypeDrawer : ChartTypeDrawer
    {
        List<List<object>> _xValues, _yValues;

        List<ChartSerieDataLabelRenderer> serieDataLabels = new List<ChartSerieDataLabelRenderer>();
        List<List<BoundingBox>> dataPointsPerSerie = new List<List<BoundingBox>>();   //One entry per value index, null for blanks.
        int _preSeriesIndex = 0;   //Drop lines and high-low lines are inserted before the series lines, in that order. Up-down bars are added after them.
        internal override bool SupportsTrendlines => true;
        internal override bool DrawSeriesOverAxes => true;
        internal override bool SupportsErrorBars => true;
        internal override bool SupportsDataTable => true;
        internal LineChartTypeDrawer(ChartRenderer svgChart, ExcelLineChart chartType) : base(svgChart, chartType)
        {
            var isStacked = chartType.IsTypeStacked();
            var isPercentStacked = chartType.IsTypePercentStacked();
            int serCounter = 0;
            _xValues = new List<List<object>>();
            _yValues = new List<List<object>>();
            //Excel takes the categories from the first series. The category ranges of the other series are ignored.
            List<object> categoryValues = null;
            foreach (ExcelLineChartSerie serie in chartType.Series)
            {
                var yValue = LoadSeriesValues(serie.Series, serie.NumberLiteralsY, serie.StringLiteralsY, false);
                SetTextValuesToZero(yValue);
                List<object> xValue;
                if (serCounter == 0)
                {
                    xValue = LoadSeriesValues(serie.XSeries, serie.NumberLiteralsX, serie.StringLiteralsX, true);
                    categoryValues = xValue;
                }
                else
                {
                    xValue = categoryValues;
                }
                if(xValue==null)
                {
                    //No x-axis. Create serie from 1..y-items.
                    xValue = yValue.Select((x, index) => (object)(double)(index + 1)).ToList();
                }
                _xValues.Add(xValue);
                _yValues.Add(yValue);

                serCounter++;
             }

            if (chartType.IsTypeStacked())
            {
                ExcelChartAxisStandard.CalculateStacked(_yValues, false, true);
            }
            else if (chartType.IsTypePercentStacked())
            {
                ExcelChartAxisStandard.CalculateStacked(_yValues, true, true);
            }

            CreateTrendlines(chartType, _xValues, _yValues);
            CreateErrorBars(chartType, _xValues, _yValues);
        }
        private void CreateDropLine(ExcelLineChart chartType)
        {
            if (chartType.DropLine == null) return;
            //Parent is the plot area rectangle, not a group, so the group is only added once, through SeriesRenderItems.
            var dropLineGroup = new GroupRenderItem(ChartRenderer.Plotarea.Rectangle) { Name = "DropLines" };
            GetAxes(chartType, out var catAx, out var valAx);
            var yBottom = GetAxisBaseY(catAx, valAx);

            var n = 1;
            foreach (var category in GetPointsByCategory(dataPointsPerSerie))
            {
                var yTop = Math.Min(category.Min(x => x.p.Top), yBottom);      //Highest point, or the axis if all points are below it.
                var yBottomEnd = Math.Max(category.Max(x => x.p.Top), yBottom); //Lowest point, or the axis if all points are above it.

                //Created with the group as parent, the line adds itself to the group.
                var dl = new LineRenderItem(dropLineGroup)
                {
                    X1 = category.Key,
                    X2 = category.Key,
                    Y1 = yTop,
                    Y2 = yBottomEnd,
                };
                dl.Name = $"DropLine {n++}";
                //TODO: DropLines should actually use the "Other Lines" DefaultDrawingObject
                dl.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, chartType.DropLine.Border, chartType.StyleManager.Style?.DropLine.BorderReference.Color, true, () => ChartRenderer.Theme.ColorScheme.Dark1.GetColor(), 0.75, DrawingRenderer.UserSpaceSettings.UserSpaceOnUse_Parent);
                dl.Style.SetDrawingPropertiesEffects(ChartRenderer.Theme, chartType.DropLine.Effect);
            }
            SeriesRenderItems.Insert(_preSeriesIndex++, dropLineGroup);
        }

        private void CreateHighLowLines(ExcelLineChart chartType)
        {
            if (chartType.HighLowLine == null || dataPointsPerSerie.Count < 2) return;
            var highLowLinesGroup = new GroupRenderItem(ChartRenderer.Plotarea.Rectangle) { Name = "HighLowLines" };

            var n = 1;
            foreach (var category in GetPointsByCategory(dataPointsPerSerie))
            {
                //A line needs values from at least two series in the group; one series alone never gets a high-low line.
                if (category.Select(x => x.serieIndex).Distinct().Count() < 2) continue;

                var hll = new LineRenderItem(highLowLinesGroup)
                {
                    X1 = category.Key,
                    X2 = category.Key,
                    Y1 = category.Max(x => x.p.Top),   //Lowest value.
                    Y2 = category.Min(x => x.p.Top),   //Highest value.
                };
                hll.Name = $"HighLowLine {n++}";
                hll.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, chartType.HighLowLine.Border, chartType.StyleManager.Style?.HighLowLine.BorderReference.Color, true, () => ChartRenderer.Theme.ColorScheme.Dark1.GetColor(), 0.75, DrawingRenderer.UserSpaceSettings.UserSpaceOnUse_Parent);
                hll.Style.SetDrawingPropertiesEffects(ChartRenderer.Theme, chartType.HighLowLine.Effect);
            }
            SeriesRenderItems.Insert(_preSeriesIndex++, highLowLinesGroup);
        }

        private void CreateUpDownBars(ExcelLineChart chartType)
        {
            if (chartType.HasUpDownBars == false || dataPointsPerSerie.Count < 2) return;
            var upDownBarsGroup = new GroupRenderItem(ChartRenderer.Plotarea.Rectangle) { Name = "UpDownBars" };

            GetAxes(chartType, out var catAx, out _);
            var gapWidth = chartType.UpDownBarGapWidth ?? 150D;    //Default 150% (CT_GapAmount).
            var barWidth = GetCategorySlotWidth(catAx) / (1 + gapWidth / 100D);

            //One bar per data point index, from the first series to the last. Series in between are ignored.
            //Two points on the same date give two overlapping bars, as in Excel.
            var firstSerie = dataPointsPerSerie[0];
            var lastSerie = dataPointsPerSerie[dataPointsPerSerie.Count - 1];
            var count = Math.Min(firstSerie.Count, lastSerie.Count);

            var n = 1;
            for (var j = 0; j < count; j++)
            {
                var first = firstSerie[j];
                var last = lastSerie[j];
                if (first == null || last == null) continue;   //Both the first and the last series need a value.

                var isUp = last.Top <= first.Top;   //Smaller y = higher value. Equal values: check which style Excel uses.
                var bar = isUp ? chartType.UpBar : chartType.DownBar;
                var styleEntry = isUp ? chartType.StyleManager.Style?.UpBar : chartType.StyleManager.Style?.DownBar;
                //Excel's default for down bars is dk1 with lumMod 75% and lumOff 25% (#3F3F3F for a black dk1), not plain dk1.
                Color? defaultFill = isUp ? ChartRenderer.Theme.ColorScheme.Light1.GetColor() : OfficeOpenXml.Utils.TypeConversion.ColorConverter.ApplyLumMod(ChartRenderer.Theme.ColorScheme.Dark1.GetColor(), 0.75, 0.25);

                var rect = new RectRenderItem(upDownBarsGroup)
                {
                    Left = first.Left - barWidth / 2,
                    Top = Math.Min(first.Top, last.Top),
                    Width = barWidth,
                    Height = Math.Abs(first.Top - last.Top),
                };
                rect.Name = (isUp ? "UpBar " : "DownBar ") + n++;

                if (bar == null || bar.Fill.IsEmpty)
                {
                    //No c:upBars/c:downBars element or no fill. Use the chart style, then the default color.
                    rect.Style.SetDrawingPropertiesFillBasic(ChartRenderer.Theme, null, styleEntry?.FillReference.Color, UserSpaceSettings.ObjectBoundingBox, defaultFill);
                }
                else
                {
                    rect.Style.SetDrawingPropertiesFill(ChartRenderer.Theme, bar.Fill, styleEntry?.FillReference.Color, UserSpaceSettings.ObjectBoundingBox, defaultFill);
                }
                rect.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, bar?.Border, styleEntry?.BorderReference.Color, true, () => ChartRenderer.Theme.ColorScheme.Dark1.GetColor(), 0.75, DrawingRenderer.UserSpaceSettings.UserSpaceOnUse_Parent);
                if (bar != null)
                {
                    rect.Style.SetDrawingPropertiesEffects(ChartRenderer.Theme, bar.Effect);
                }
            }
            //Excel draws the up-down bars on top of the series lines, unlike drop lines and high-low lines.
            SeriesRenderItems.Add(upDownBarsGroup);
        }
        private void GetAxes(ExcelLineChart chartType, out ChartAxisRenderer catAx, out ChartAxisRenderer valAx)
        {
            if (chartType.UseSecondaryAxis)
            {
                valAx = ChartRenderer.SecondVerticalAxis;
                catAx = ChartRenderer.SecondHorizontalAxis;
                if (catAx == null || (catAx.Axis.Deleted && catAx.Values == null))
                {
                    catAx = ChartRenderer.HorizontalAxis;
                }
            }
            else
            {
                valAx = ChartRenderer.VerticalAxis;
                catAx = ChartRenderer.HorizontalAxis;
            }
        }
        /// <summary>
        /// The width of one category: the distance between two categories on a text axis, one base unit on a date axis.
        /// </summary>
        private static double GetCategorySlotWidth(ChartAxisRenderer catAx)
        {
            if (catAx.IsDateAutoAxis || catAx.Axis.IsDate)
            {
                var d = DateTime.FromOADate(catAx.Min);
                DateTime next;
                switch (catAx.GetBaseUnit())
                {
                    case eTimeUnit.Years: next = d.AddYears(1); break;
                    case eTimeUnit.Months: next = d.AddMonths(1); break;
                    default: next = d.AddDays(1); break;
                }
                return Math.Abs(catAx.GetPositionInPlotarea(next.ToOADate()) - catAx.GetPositionInPlotarea(d.ToOADate()));
            }
            //Text axis: AddLine places category i at x = i + 1.
            return Math.Abs(catAx.GetPositionInPlotarea(2D) - catAx.GetPositionInPlotarea(1D));
        }
        private static IOrderedEnumerable<IGrouping<double, (int serieIndex, BoundingBox p)>> GetPointsByCategory(List<List<BoundingBox>> points)
        {
            return points.SelectMany((serie, serieIndex) => serie.Select(p => (serieIndex, p)))
                         .Where(x => x.p != null && double.IsNaN(x.p.Left) == false && double.IsNaN(x.p.Top) == false)
                         .GroupBy(x => Math.Round(x.p.Left, 3))
                         .OrderBy(g => g.Key);
        }

        internal override int DrawSeries(int startSerie)
        {
            var lct = (ExcelLineChart)_chartType;
            _preSeriesIndex = 0;
            for (var i = 0; i < _xValues.Count; i++)
            {
                var xSerie = _xValues[i];
                var ySerie = _yValues[i];
                var serie = lct.Series[i];

                ChartSerieDataLabelRenderer datalabel = null;
                var dlbl = GetDataLabel(lct, serie);
                if (dlbl != null)
                {
                    datalabel = new ChartSerieDataLabelRenderer(ChartRenderer, dlbl, ChartRenderer.Bounds, serie, xSerie, ySerie, i);
                    serieDataLabels.Add(datalabel);
                }

                var dataPoints = new List<BoundingBox>();
                dataPointsPerSerie.Add(dataPoints);

                AddLine(_chartType.As.Chart.LineChart, serie, xSerie, ySerie, dataPoints, i, startSerie);

                if (datalabel != null)
                {
                    for (int j = 0; j < dataPoints.Count; j++)
                    {
                        //j is the value index, so blanks no longer shift the labels after them.
                        if (dataPoints[j] != null) datalabel.SetParentPoint(dataPoints[j], j);
                    }
                }
            }

            CreateDropLine(lct);
            CreateHighLowLines(lct);
            CreateUpDownBars(lct);
            
            //Append Trendline render items.
            foreach (var tr in Trendlines)
            {
                tr.CreateRenderCoordinatesAndDatalabel();
                tr.AppendRenderItems(SeriesRenderItems);
            }

            //Datalabels use the chart area as parent as they can be positioned on the entire chart.

            //Add data labels for trendlines after the trendline has been rendered, to ensure they are on top of the line.
            foreach (var tr in Trendlines)
            {
                if (tr.DataLabel != null)
                {
                    tr.DataLabel.AppendRenderItems(ChartAreaRenderItems);
                }
            }

            //Date series labels
            foreach (var dataLabel in serieDataLabels)
            {
                dataLabel.AppendRenderItems(ChartAreaRenderItems);
            }
            return _chartType.Series.Count;
        }
        /// <summary>
        /// The data labels of the series. Labels set on the chart type apply to the series that have none of their own,
        /// if they show anything.
        /// </summary>
        private static ExcelChartDataLabel GetDataLabel(ExcelLineChart chartType, ExcelLineChartSerie serie)
        {
            if (serie.HasDataLabel)
            {
                return serie.DataLabel;
            }
            if (chartType.HasDataLabel)
            {
                var dl = chartType.DataLabel;
                if (dl.ShowValue || dl.ShowCategory || dl.ShowSeriesName || dl.ShowPercent)
                {
                    return dl;
                }
            }
            return null;
        }

        private new void SumSeries(List<List<object>> series)
        {
            for(var i=1;i < series.Count;i++)
            {
                for(var j=0;j < series[i].Count;j++)
                {
                    series[i][j] = ConvertUtil.GetValueDouble(series[i][j]) + ConvertUtil.GetValueDouble(series[i-1][j]);
                }
            }
        }

        int _totalDataPoints = 0;

        private void AddLine(ExcelLineChart chartType, ExcelLineChartSerie serie, List<object> xValues, List<object> yValues, List<BoundingBox> dataPoints, int serieIndex, int startSerie)
        {            
            ChartAxisRenderer yAxis, xAxis;
            
            if (chartType.UseSecondaryAxis)
            {
                yAxis = ChartRenderer.SecondVerticalAxis;
                xAxis = ChartRenderer.SecondHorizontalAxis;
                if(xAxis==null || (xAxis.Axis.Deleted && xAxis.Values==null))
                {
                    xAxis = ChartRenderer.HorizontalAxis;
                }
            }
            else
            {
                yAxis = ChartRenderer.VerticalAxis;
                xAxis = ChartRenderer.HorizontalAxis;
            }

            var linePath = new PathRenderItem(ChartRenderer.Plotarea.Rectangle);
            var dataPointOverrides = new List<LineRenderItem>();
            var coords = new List<double>();
            var markerItems = new List<RenderItem>();
            var errorBars = new List<RenderItem>();

            var hasMarker = serie.ShouldDisplayMarker;
            var hasErrorBars = serie.HasErrorBars();
            var nullPos = new List<(int index, object nullValue)>();
            var isNa = false;

            //With vary colors, a single line series has one line per segment, colored as the point the segment ends at.
            var varyColors = chartType.VaryColors && chartType.Series.Count == 1 && serie.Smooth == false &&
                             (serie.Border.IsEmpty || serie.Border.Fill.IsEmpty);
            double prevX = 0, prevY = 0;
            var hasPrev = false;

            _totalDataPoints = serie?.DataPoints?.Count == null ? 0 : serie.DataPoints.Count;
            if(_totalDataPoints == 0 && yValues.Count > 0)
            {
                _totalDataPoints = yValues.Count;
            }

            for (var i = 0; i < yValues.Count; i++)
            {
                double x;
                if (xValues == null || (xAxis.AutoAxisType==eAxisType.Cat && xValues.Count > 0))
                {
                    x = (double)i + 1;
                }
                else if (i < xValues.Count)
                {
                    x = ConvertUtil.GetValueDouble(xValues[i], false, true);
                }
                else
                {
                    //More values than categories (the categories come from the first series). On a date axis the value has no date to be placed on.
                    dataPoints.Add(null);
                    continue;
                }

                var y = ConvertUtil.GetValueDouble(yValues[i], false, true);                
                var xPos = xAxis.GetPositionInPlotarea(x);
                var yPos = yAxis.GetPositionInPlotarea(y);

                //Handle blanks and #N/A
                if(double.IsNaN(yPos))
                {
                    if (_chartType.DisplayBlanksAs != eDisplayBlanksAs.Span)
                    {
                        if (yValues[i] is ExcelErrorValue ev && ev.Type == ErrorValues.NAError.Type)
                        {
                            if (chartType.DisplayNaAsBlank)
                            {
                                yValues[i] = null;
                            }
                            else
                            {
                                isNa = true;
                            }
                        }

                        if (yValues[i] == null)
                        {
                            if (_chartType.DisplayBlanksAs == eDisplayBlanksAs.Zero)
                            {
                                yPos = yAxis.GetPositionInPlotarea(0);
                            }
                            coords.Add(xPos);
                            coords.Add(yPos);
                        }
                    }
                }
                else
                {
                    coords.Add(xPos);
                    coords.Add(yPos);
                }

                BoundingBox pt = null;
                if (double.IsNaN(yPos) == false)
                {

                    //Log point within chart coordinate system
                    pt = new BoundingBox(xPos, yPos, 0, 0);
                    pt.Parent = ChartRenderer.Plotarea.Rectangle;
                }
                else
                {
                    if (chartType.DisplayBlanksAs == eDisplayBlanksAs.Gap && isNa==false)
                    {
                        var c = coords.Count - 1;
                        nullPos.Add((c-(c % 2), yValues[i])); //Mod 2 as coordiantes always are in pairs in paths here.
                    }
                    isNa = false;
                }

                if (hasErrorBars)
                {
                    errorBars.AddRange(ErrorBars.GetErrorBarRenderItem(i, xAxis, yAxis, x, y, xPos, yPos));
                }
                if (pt != null)
                {
                    //Default values in excel, overridden by SetMarker if the point has a marker.
                    pt.Width = 5;
                    pt.Height = 5;
                    pt.Name = $"Line_DataPoint{i}";
                }
                if (hasMarker && yValues[i] != null)
                {
                    SetMarker(serie, serie.Marker, markerItems, xPos, yPos, pt, startSerie + serieIndex);
                }

                if (varyColors)
                {
                    if (pt != null)
                    {
                        if (hasPrev && serie.DataPoints.ContainsKey(i) == false)
                        {
                            dataPointOverrides.Add(GetVaryColorSegment(chartType, serie, i, yValues.Count, prevX, prevY, xPos, yPos));
                        }
                        prevX = xPos;
                        prevY = yPos;
                        hasPrev = true;
                    }
                    else if (chartType.DisplayBlanksAs == eDisplayBlanksAs.Gap)
                    {
                        hasPrev = false;
                    }
                }

                //Draw individual formatted lines between points, if the previous point has a different formatting than the current point.
                if (i > 0 && serie.DataPoints.ContainsKey(i))
                {
                    var dp = serie.DataPoints[i];
                    var lineDp = new LineRenderItem(ChartRenderer.Plotarea.Rectangle);
                    lineDp.X1 = coords[coords.Count - 4];
                    lineDp.Y1 = coords[coords.Count - 3];
                    lineDp.X2 = xPos;
                    lineDp.Y2 = yPos;

                    if(dp.HasMarker())
                    {
                        if(hasMarker==false)
                        {
                            SetMarker(serie, dp.Marker, markerItems, xPos, yPos, pt, startSerie + serieIndex);
                        }
                        else
                        {
                            var mi = markerItems[markerItems.Count - 1];
                            mi.Style.SetDrawingPropertiesFill(ChartRenderer.Theme, dp.Marker.Fill, chartType.StyleManager.Style?.DataPointMarker.FillReference.Color, UserSpaceSettings.ObjectBoundingBox, ChartDrawingObject.GetLegacySeriesColor(ChartRenderer.Theme, ChartRenderer.Chart, serie.Index, ChartDrawingObject.GetLegacySeriesCount(ChartRenderer.Chart)) ?? ChartTypeDrawer.GetVaryColor(ChartRenderer.Theme, ChartRenderer.Chart.StyleManager, serie.Index + startSerie, _totalDataPoints/6, chartType.Series.Count == 1));
                            mi.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, dp.Marker.Border, chartType.StyleManager.Style?.DataPointMarker.BorderReference.Color, 
                                serie.Border.Fill.Style != eFillStyle.NoFill, 
                                ()=> ChartDrawingObject.GetLegacySeriesColor(ChartRenderer.Theme, ChartRenderer.Chart, serie.Index, ChartDrawingObject.GetLegacySeriesCount(ChartRenderer.Chart)) ?? ChartTypeDrawer.GetVaryColor(ChartRenderer.Theme, ChartRenderer.Chart.StyleManager, serie.Index + startSerie, _totalDataPoints/6, true));
                        }
                    }
                    lineDp.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, dp.Border, chartType.StyleManager.Style?.SeriesLine.BorderReference.Color, true, () => ChartDrawingObject.GetLegacySeriesColor(ChartRenderer.Theme, ChartRenderer.Chart, serie.Index, ChartDrawingObject.GetLegacySeriesCount(ChartRenderer.Chart)) ?? ChartTypeDrawer.GetVaryColor(ChartRenderer.Theme, ChartRenderer.Chart.StyleManager, serie.Index + startSerie, _totalDataPoints / 6, chartType.Series.Count == 1), ChartDrawingObject.GetLegacyLineSeriesWidth((int)ChartRenderer.Chart.Style));
                    lineDp.Style.SetDrawingPropertiesEffects(ChartRenderer.Theme, dp.Effect);
                    SetDefaultLineCap(lineDp.Style, dp.Border);
                    dataPointOverrides.Add(lineDp);
                }
                dataPoints.Add(pt);   //One entry per value index, null for blanks and #N/A.
            }

            if (serie.Smooth && coords.Count > 2)
            {
                if (nullPos.Count == 0)
                {
                    AddSmoothLine(linePath, coords);
                }
                else
                {
                    AddSmoothLineWithNullHandling(linePath, coords, nullPos);
                }
            }
            else
            {
                if (nullPos.Count == 0)
                {
                    linePath.Commands.Add(new PathCommand(PathCommandType.Move, coords.ToArray()));
                }
                else
                {
                    AddPathCommandWithNullHandling(linePath, coords, nullPos);
                }
            }
            linePath.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, serie.Border, chartType.StyleManager.Style?.SeriesLine.BorderReference.Color, true, () => ChartDrawingObject.GetLegacySeriesColor(ChartRenderer.Theme, ChartRenderer.Chart, serie.Index, ChartDrawingObject.GetLegacySeriesCount(ChartRenderer.Chart)) ?? ChartTypeDrawer.GetVaryColor(ChartRenderer.Theme, ChartRenderer.Chart.StyleManager, serie.Index, chartType.Series.Count() / 6, true), ChartDrawingObject.GetLegacyLineSeriesWidth((int)ChartRenderer.Chart.Style));
            ChartTypeFallback.ApplyLine3DRibbonColor(linePath.Style, ChartRenderer.Theme, chartType, serie);
            linePath.Style.SetDrawingPropertiesEffects(ChartRenderer.Theme, serie.Effect);
            linePath.Style.FillColor = "none";    //No fill for line
            linePath.Style.StrokeMiterLimit = 4;  //A much higher value of the miter limit, might cause the "spike" to get beyond the data point on the vertical scale..
            linePath.Style.LineJoin = LineJoin.Round;
            SetDefaultLineCap(linePath.Style, serie.Border);
            if (varyColors == false)
            {
                SeriesRenderItems.Add(linePath);
            }
            SeriesRenderItems.AddRange(dataPointOverrides);
            SeriesRenderItems.AddRange(markerItems);
            SeriesRenderItems.AddRange(errorBars);
        }

        /// <summary>
        /// Excel draws the ends of a line series round when its a:ln has no cap attribute, for example in charts
        /// made by other tools without a chart style part. An explicit cap is set by SetDrawingPropertiesBorder.
        /// </summary>
        private static void SetDefaultLineCap(RenderItemStyle style, ExcelDrawingBorder border)
        {
            if (border == null || border.HasLineCap == false)
            {
                style.LineCap = LineCap.Round;
            }
        }

        private LineRenderItem GetVaryColorSegment(ExcelLineChart chartType, ExcelLineChartSerie serie, int pointIndex, int pointCount, double x1, double y1, double x2, double y2)
        {
            var segment = new LineRenderItem(ChartRenderer.Plotarea.Rectangle);
            segment.X1 = x1;
            segment.Y1 = y1;
            segment.X2 = x2;
            segment.Y2 = y2;
            var color = ChartDrawingObject.GetLegacySeriesColor(ChartRenderer.Theme, ChartRenderer.Chart, pointIndex, pointCount) ?? ChartTypeDrawer.GetVaryColor(ChartRenderer.Theme, ChartRenderer.Chart.StyleManager, pointIndex, pointCount / 6, true);
            segment.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, serie.Border, chartType.StyleManager.Style?.SeriesLine.BorderReference.Color, true, () => color, ChartDrawingObject.GetLegacyLineSeriesWidth((int)ChartRenderer.Chart.Style));
            segment.Style.SetDrawingPropertiesEffects(ChartRenderer.Theme, serie.Effect);
            segment.Style.LineCap = LineCap.Round;
            return segment;
        }

        private void AddSmoothLineWithNullHandling(PathRenderItem linePath, List<double> coords, List<(int index, object nullValue)> nullPos)
        {
            var start = 0;
            foreach (var item in nullPos)
            {
                var pos = item.Item1;
                if (pos - start > 0)
                {
                    AddSmoothLine(linePath, coords.GetRange(start, pos - start));
                }
                start = pos + 1;
                if ((start % 2) != 0) start++;
            }

            if (start < coords.Count - 1)
            {
                AddSmoothLine(linePath, coords.GetRange(start, coords.Count - start));
            }
        }

        private void AddSmoothLine(PathRenderItem linePath, List<double> coords)
        {
            var smoothCoords = new List<double>();
            int n = coords.Count / 2;                 // number of points

            double X(int i) => coords[i * 2];
            double Y(int i) => coords[i * 2 + 1];

            const double f = 1d / 6d;
            for (int i = 0; i < n - 1; i++)
            {
                int i0 = Math.Max(i - 1, 0);          // repeat the first point at the start
                int i1 = i;
                int i2 = i + 1;
                int i3 = Math.Min(i + 2, n - 1);      // repeat the last point at the end

                smoothCoords.Add(X(i1) + (X(i2) - X(i0)) * f);
                smoothCoords.Add(Y(i1) + (Y(i2) - Y(i0)) * f);
                smoothCoords.Add(X(i2) - (X(i3) - X(i1)) * f);
                smoothCoords.Add(Y(i2) - (Y(i3) - Y(i1)) * f);
                smoothCoords.Add(X(i2));
                smoothCoords.Add(Y(i2));
            }

            linePath.Commands.Add(new PathCommand(PathCommandType.Move, coords[0], coords[1]));
            linePath.Commands.Add(new PathCommand(PathCommandType.CubicBézier, smoothCoords.ToArray()));
        }
        private void AddPathCommandWithNullHandling(PathRenderItem linePath, List<double> coords, List<(int,object)> nullPos)
        {
            var start = 0;
            foreach(var item in nullPos)
            {
                var pos = item.Item1;
                if (pos - start > 0)
                {
                    var cmd = new PathCommand(PathCommandType.Move, coords.GetRange(start, pos - start).ToArray());
                    linePath.Commands.Add(cmd);
                    //ruins ChartForSvg0
                    //linePath.Commands.Add(new PathCommand(PathCommandType.End));
                }
                start = pos + 1;
                if ((start % 2) != 0) start++;
            }

            if(start < coords.Count - 1)
            {
                var cmd = new PathCommand(PathCommandType.Move, coords.GetRange(start, coords.Count - start).ToArray());
                linePath.Commands.Add(cmd);
            }
        }

        private void SetMarker(ExcelLineChartSerie serie, ExcelChartMarker marker, List<RenderItem> markerItems, double xPos, double yPos, BoundingBox pt, int index)
        {
            float mx = (float)xPos;
            float my = (float)yPos;
            var ls = LineMarkerHelper.GetMarkerItem(ChartRenderer, serie, marker, mx, my, false, index);
            //Excel draws the series effects (glow, shadow) on the markers too, unless the marker has an effect list of its own.
            if (ChartRenderer.Chart.IsType3D() == false)
            {
                ls.Style.SetDrawingPropertiesEffects(ChartRenderer.Theme, marker.Effect.HasEffectList ? marker.Effect : serie.Effect);
            }
            SeriesClipMargin = Math.Max(SeriesClipMargin, marker.Size / 2d + (ls.Style?.BorderWidth ?? 0D) / 2d + (ls.Style?.GlowRadius ?? 0D));
            if (serie.Marker.Style == eMarkerStyle.Plus || serie.Marker.Style == eMarkerStyle.X || serie.Marker.Style == eMarkerStyle.Star)
            {
                if (serie.Marker.Fill.IsEmpty == false)
                {
                    markerItems.Add(LineMarkerHelper.GetMarkerBackground(ChartRenderer, serie, mx, my, false));
                }
                if(serie.Marker.Border.IsEmpty)
                {
                    ls.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, serie.Border, ChartRenderer.Chart.StyleManager.Style?.DataPointMarker.BorderReference.Color, true, () => ChartDrawingObject.GetLegacySeriesColor(ChartRenderer.Theme, ChartRenderer.Chart, serie.Index, ChartDrawingObject.GetLegacySeriesCount(ChartRenderer.Chart)) ?? ChartTypeDrawer.GetVaryColor(ChartRenderer.Theme, ChartRenderer.Chart.StyleManager, index, _totalDataPoints / 6, false), 0.75d);
                }
            }
            markerItems.Add(ls);

            if (pt != null)
            {
                pt.Width = ls.Width;
                pt.Height = ls.Height;
            }
        }

        internal override Color? DefaultBorderColor => ChartRenderer.Theme.ColorScheme.Accent1.GetColor();

        internal override Color? DefaultFillColor => null;

        public override void AppendRenderItems(List<Transform> renderItems)
        {
            renderItems.AddRange(ChartAreaRenderItems);
            GroupRenderItem SerieGroup = new GroupRenderItem(ChartRenderer.Plotarea.Group);
            SerieGroup.Name = "LineChart_SeriesItems";

            SeriesRenderItems.ForEach(x => SerieGroup.AddChildItem(x));
        }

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
