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
        List<List<BoundingBox>> dataPointsPerSerie = new List<List<BoundingBox>>();
        internal override bool SupportsTrendlines => true;
        internal override bool SupportsErrorBars => true;
        internal override bool SupportsDataTable => true;
        internal LineChartTypeDrawer(ChartRenderer svgChart, ExcelLineChart chartType) : base(svgChart, chartType)
        {
            var isStacked = chartType.IsTypeStacked();
            var isPercentStacked = chartType.IsTypePercentStacked();
            int serCounter = 0;
            _xValues = new List<List<object>>();
            _yValues = new List<List<object>>();
            foreach (ExcelLineChartSerie serie in chartType.Series)
            {
                var yValue = LoadSeriesValues(serie.Series, serie.NumberLiteralsY, serie.StringLiteralsY, false);
                var xValue = LoadSeriesValues(serie.XSeries, serie.NumberLiteralsX, serie.StringLiteralsX, true);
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
        List<LineRenderItem> _dropLines=null;
        private void CreateDropLine(ExcelLineChart chartType, List<List<BoundingBox>> coords)
        {
            if (chartType.DropLine == null) return;
            _dropLines=new List<LineRenderItem>();
            var categories = GetPointsByCategory(coords);

            var n = 1;
            foreach (var category in categories)
            {
                var y = category.Max(x => x.p.Top);

                var catAxis = chartType.UseSecondaryAxis ? ChartRenderer.SecondHorizontalAxis : ChartRenderer.HorizontalAxis;
                var valAxis = chartType.UseSecondaryAxis ? ChartRenderer.SecondVerticalAxis : ChartRenderer.VerticalAxis;
                var yBottom = GetAxisBaseY(catAxis, valAxis);
                var bb = ChartRenderer.Plotarea.Group;

                var yTop = Math.Min(category.Min(x => x.p.Top), yBottom);      //Highest point, or the axis if all points are below it.
                var yBottomEnd = Math.Max(category.Max(x => x.p.Top), yBottom); //Lowest point, or the axis if all points are above it.

                var dl = new LineRenderItem(bb)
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

                _dropLines.Add(dl);
            }
        }
        List<LineRenderItem> _highLowLines = null;
        private void CreateHighLowLines(ExcelLineChart chartType, List<List<BoundingBox>> coords)
        {
            if (chartType.HighLowLine == null || coords.Count < 2) return;
            _highLowLines = new List<LineRenderItem>();
            var categories = GetPointsByCategory(coords);

            var n = 1;
            foreach (var category in categories)
            {
                //A line needs values from at least two series in the group; one series alone never gets a high-low line.
                if (category.Select(x => x.serieIndex).Distinct().Count() < 2) continue;

                var yLow = category.Max(x => x.p.Top);
                var yHigh = category.Min(x => x.p.Top);
                var hll = new LineRenderItem(ChartRenderer.Plotarea.Group)
                {
                    X1 = category.Key,
                    X2 = category.Key,
                    Y1 = yLow,
                    Y2 = yHigh,
                };
                hll.Name = $"HighLowLine {n++}";
                //TODO: DropLines should actually use the "Other Lines" DefaultDrawingObject
                hll.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, chartType.HighLowLine.Border, chartType.StyleManager.Style?.HighLowLine.BorderReference.Color, true, () => ChartRenderer.Theme.ColorScheme.Dark1.GetColor(), 0.75, DrawingRenderer.UserSpaceSettings.UserSpaceOnUse_Parent);
                hll.Style.SetDrawingPropertiesEffects(ChartRenderer.Theme, chartType.HighLowLine.Effect);

                _highLowLines.Add(hll);
            }
        }

        private static IOrderedEnumerable<IGrouping<double, (int serieIndex, BoundingBox p)>> GetPointsByCategory(List<List<BoundingBox>> coords)
        {
            return coords.SelectMany((points, serieIndex) => points.Select(p => (serieIndex, p)))
                                   .Where(x => double.IsNaN(x.p.Left) == false && double.IsNaN(x.p.Top) == false)
                                   .GroupBy(x => Math.Round(x.p.Left, 3))
                                   .OrderBy(g => g.Key);
        }

        internal override int DrawSeries(int startSerie)
        {
            var lct = (ExcelLineChart)_chartType;
            var coords = new List<List<BoundingBox>>();
            for (var i = 0; i < _xValues.Count; i++)
            {
                var xSerie = _xValues[i];
                var ySerie = _yValues[i];
                var serie = lct.Series[i];

                if (serie.HasDataLabel)
                {
                    var datalabel = new ChartSerieDataLabelRenderer(ChartRenderer, serie.DataLabel, ChartRenderer.Bounds, serie, xSerie, ySerie, i);
                    serieDataLabels.Add(datalabel);
                }


                var dataPoints = new List<BoundingBox>();
                coords.Add(dataPoints);

                AddLine(_chartType.As.Chart.LineChart, serie, xSerie, ySerie, dataPoints, i, startSerie);

                dataPointsPerSerie.Add(dataPoints);

                if (serie.HasDataLabel)
                {
                    for (int j = 0; j < dataPoints.Count; j++)
                    {
                        serieDataLabels[i].SetParentPoint(dataPoints[j], j);
                    }
                }
            }

            CreateDropLine(lct, coords);
            CreateHighLowLines(lct, coords);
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
                else
                {
                    x = ConvertUtil.GetValueDouble(xValues[i], false, true);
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
                if (hasMarker && yValues[i]!=null)
                {
                    SetMarker(serie, serie.Marker, dataPoints, markerItems, xPos, yPos, pt, startSerie+serieIndex);
                }
                else
                {
                    if (pt != null)
                    {
                        //Default values in excel
                        pt.Width = 5;
                        pt.Height = 5;
                        pt.Name = $"Line_DataPoint{dataPoints.Count}";
                        dataPoints.Add(pt);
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
                            SetMarker(serie, dp.Marker, dataPoints, markerItems, xPos, yPos, pt, startSerie + i);
                        }
                        else
                        {
                            var mi = markerItems[markerItems.Count - 1];
                            markerItems[i].Style.SetDrawingPropertiesFill(ChartRenderer.Theme, dp.Marker.Fill, chartType.StyleManager.Style?.DataPointMarker.FillReference.Color, UserSpaceSettings.ObjectBoundingBox, ChartTypeDrawer.GetVaryColor(ChartRenderer.Theme, null, serie.Index + startSerie, _totalDataPoints/6, chartType.Series.Count == 1));
                            markerItems[i].Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, dp.Marker.Border, chartType.StyleManager.Style?.DataPointMarker.FillReference.Color, 
                                serie.Border.Fill.Style != eFillStyle.NoFill, 
                                ()=> ChartTypeDrawer.GetVaryColor(ChartRenderer.Theme, null, serie.Index + startSerie, _totalDataPoints/6, true));
                        }
                    }
                    lineDp.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, dp.Border, chartType.StyleManager.Style?.SeriesLine.BorderReference.Color, true, () => ChartTypeDrawer.GetVaryColor(ChartRenderer.Theme, null, serie.Index + startSerie, _totalDataPoints / 6, chartType.Series.Count == 1), 3);
                    lineDp.Style.SetDrawingPropertiesEffects(ChartRenderer.Theme, dp.Effect);
                    dataPointOverrides.Add(lineDp);
                }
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
            linePath.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, serie.Border, chartType.StyleManager.Style?.SeriesLine.BorderReference.Color, true, () => ChartTypeDrawer.GetVaryColor(ChartRenderer.Theme, null, serie.Index, chartType.Series.Count() / 6, true), 3);
            linePath.Style.SetDrawingPropertiesEffects(ChartRenderer.Theme, serie.Effect);
            linePath.Style.FillColor = "none";    //No fill for line
            linePath.Style.StrokeMiterLimit = 4;  //A much higher value of the miter limit, might cause the "spike" to get beyond the data point on the vertical scale..
            linePath.Style.LineJoin = LineJoin.Round;
            SeriesRenderItems.Add(linePath);
            SeriesRenderItems.AddRange(dataPointOverrides);
            SeriesRenderItems.AddRange(markerItems);
            SeriesRenderItems.AddRange(errorBars);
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

        private void SetMarker(ExcelLineChartSerie serie, ExcelChartMarker marker, List<BoundingBox> dataPoints, List<RenderItem> markerItems, double xPos, double yPos, BoundingBox pt, int index)
        {
            float mx = (float)xPos;
            float my = (float)yPos;
            var ls = LineMarkerHelper.GetMarkerItem(ChartRenderer, serie, marker, mx, my, false, index);
            if (serie.Marker.Style == eMarkerStyle.Plus || serie.Marker.Style == eMarkerStyle.X || serie.Marker.Style == eMarkerStyle.Star)
            {
                if (serie.Marker.Fill.IsEmpty == false)
                {
                    markerItems.Add(LineMarkerHelper.GetMarkerBackground(ChartRenderer, serie, mx, my, false));
                }
                if(serie.Marker.Border.IsEmpty)
                {
                    ls.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, serie.Border, ChartRenderer.Chart.StyleManager.Style?.DataPointMarker.BorderReference.Color, true, () => ChartTypeDrawer.GetVaryColor(ChartRenderer.Theme, null, index, _totalDataPoints / 6, false), 0.75d);
                }
            }
            markerItems.Add(ls);

            if (pt != null)
            {
                pt.Width = ls.Width;
                pt.Height = ls.Height;
                dataPoints.Add(pt);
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

            //ChartRenderer.Plotarea.Group.AddChildItem(SerieGroup);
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
