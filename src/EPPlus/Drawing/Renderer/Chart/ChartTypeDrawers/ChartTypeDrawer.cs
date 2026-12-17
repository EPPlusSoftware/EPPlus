using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.Export.ImageRenderer.Svg.Chart.ChartTypeDrawers;
using EPPlus.Export.ImageRenderer.Utils;
using EPPlus.Graphics;
using EPPlusImageRenderer;
using EPPlusImageRenderer.RenderItems;
using EPPlusImageRenderer.Svg;
using OfficeOpenXml;
using OfficeOpenXml.DigitalSignatures;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Chart.ChartEx;
using OfficeOpenXml.Drawing.Chart.Style;
using OfficeOpenXml.Drawing.Renderer.Chart.ChartTypeDrawers;
using OfficeOpenXml.Drawing.Renderer.Chart.Defaults;
using OfficeOpenXml.Drawing.Style.Coloring;
using OfficeOpenXml.Drawing.Theme;
using OfficeOpenXml.ExternalReferences;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;
using System.Drawing;
using System.Linq;

namespace EPPlus.Export.ImageRenderer.Svg.Chart
{
    internal abstract class ChartTypeDrawer : ChartDrawingObjectWithBackground
    {
        internal protected ExcelChart _chartType;
        internal List<ChartTrendlineRenderer> Trendlines { get; } = new List<ChartTrendlineRenderer>();
        internal ChartErrorBarRenderer ErrorBars { get; private set; }
        internal virtual bool SupportsTrendlines { get { return false; } }
        /// <summary>
        /// If the series are drawn over the axis lines and tick marks. Excel draws bar and column series under the axes and line series over them.
        /// </summary>
        internal virtual bool DrawSeriesOverAxes { get { return false; } }
        internal virtual bool SupportsErrorBars { get { return false; } }
        internal virtual bool SupportsUpDownBars { get { return false; } }
        internal virtual bool SupportsDataTable { get { return false; } }
        internal ChartTypeDrawer(ChartRenderer svgChart,  ExcelChart chartType) : base(svgChart)
        {
            _chartType = chartType;
            //Avoid null-refs
            Rectangle = new RectRenderItem(svgChart.Bounds);
        }
        /// <summary>
        /// Returns the serie count for the chart type and previouse chart types. This is used to determin the color of the series.
        /// </summary>
        /// <param name="startSerie"></param>
        /// <returns></returns>
        internal abstract int DrawSeries(int startSerie);



        protected List<object> LoadSeriesValues(string serieAddressInput, double[] numLiterals, string[] strLiterals, bool addTrendlineForward)
        {
            string serieAddress = serieAddressInput;

            //Some addresses are split and within parenthesis
            if (serieAddressInput.StartsWith("("))
            {
                serieAddress = serieAddressInput.Trim('(', ')');
            }

            List<object> values = new List<object>();
            if (numLiterals != null)
            {
                values.AddRange(numLiterals.Select(x => (object)x));
            }
            else if (strLiterals != null)
            {
                values.AddRange(strLiterals.Select(x => (object)x));
            }
            else
            {
                if (string.IsNullOrEmpty(serieAddress))
                {
                    return null;
                }
                var address = new ExcelAddressBase(serieAddress);

                if (address.Addresses != null && address.Addresses.Count > 1)
                {
                    foreach (var splitAddress in address.Addresses)
                    {
                        FillValuesFromAddress(splitAddress, ref values);
                    }
                }
                else
                {
                    FillValuesFromAddress(address, ref values);
                }
            }

            //Make room for forward on trendlines.
            if(addTrendlineForward)
            {
                AddTrendlineForwarding(ChartRenderer, values);
            }

            return values;
        }

        private ChartAxisRenderer GetAxis(string id)
        {
            if(ChartRenderer.HorizontalAxis?.Axis.Id==id)
            {
                return ChartRenderer.HorizontalAxis;
            }
            if(ChartRenderer.VerticalAxis?.Axis.Id == id)
            {
                return ChartRenderer.VerticalAxis;
            }
            if (ChartRenderer.SecondHorizontalAxis?.Axis.Id == id)
            {
                return ChartRenderer.SecondHorizontalAxis;
            }
            if (ChartRenderer.SecondVerticalAxis?.Axis.Id == id)
            {
                return ChartRenderer.SecondVerticalAxis;
            }
            return null;
        }

        /// <summary>
        /// Add items for trendline forwarding.
        /// </summary>
        /// <param name="axisRenderer"></param>
        /// <param name="list"></param>
        internal static void AddTrendlineForwarding(ChartRenderer chartRenderer, List<object> list)
        {
            if (chartRenderer.TrendLineForward > 0 && list.Count > 0)
            {
                for (double i = 0; i < chartRenderer.TrendLineForward; i += 1)
                {
                    list.Add(GetAdjacentCategory(list[list.Count - 1], 1));
                }
            }
        }

        /// <summary>
        /// Adds items before the first category for the backward forecast of trendlines.
        /// Only for date axes, where the categories are placed by their value.
        /// </summary>
        internal static void AddTrendlineBackward(ChartRenderer chartRenderer, List<object> list)
        {
            if (chartRenderer.TrendLineBackward > 0 && list.Count > 0)
            {
                for (double i = 0; i < chartRenderer.TrendLineBackward; i += 1)
                {
                    list.Insert(0, GetAdjacentCategory(list[0], -1));
                }
            }
        }

        /// <summary>
        /// The category one step before or after <paramref name="category"/>. Dates are moved by days and numbers by one.
        /// Other categories get an empty text.
        /// </summary>
        private static object GetAdjacentCategory(object category, int step)
        {
            var arr = category as object[];
            var value = arr != null && arr.Length > 3 ? arr[3] : category;
            if (value is DateTime dt)
            {
                var date = dt.AddDays(step);
                if (arr == null) return date;
                //Same layout as the source categories (text, address, header, sort value). The address keeps the item unique.
                return new object[] { "", $"{arr[1]}#Trendline{date.ToOADate()}", arr[2], date };
            }
            if (arr == null && ConvertUtil.IsExcelNumeric(category))
            {
                return ConvertUtil.GetValueDouble(category) + step;
            }
            return "";
        }

        /// <summary>
        /// Excel plots text in a value range as zero, for example a header cell included in the range.
        /// Blanks (null) and error values are kept, as they are handled by DisplayBlanksAs and DisplayNaAsBlank.
        /// </summary>
        protected static void SetTextValuesToZero(List<object> values)
        {
            if (values == null) return;
            for (var i = 0; i < values.Count; i++)
            {
                if (values[i] is string)
                {
                    values[i] = 0D;
                }
            }
        }

        protected void FillValuesFromAddress(ExcelAddressBase address, ref List<object> values)
        {
            if (address.IsExternal)
            {
                var wb = Chart.WorkSheet.Workbook;
                var extWb = wb.ExternalLinks[address.ExternalReferenceIndex - 1] as ExcelExternalWorkbook;
                if (extWb != null)
                {
                    var wsName = address.WorkSheetName;
                    if (extWb.Package == null)
                    {
                        var extWs = extWb.CachedWorksheets[wsName];
                        FillExternalValues(extWs, address, ref values);
                    }
                    else
                    {
                        var ws = extWb.Package.Workbook.Worksheets[wsName];
                        FillInternalValues(ws, address, ref values);
                    }
                }
            }
            else
            {
                var wsName = address.WorkSheetName;

                if (string.IsNullOrEmpty(wsName))
                {
                    wsName = Chart.WorkSheet.Name;
                }

                var ws = Chart.WorkSheet.Workbook.Worksheets[wsName];
                FillInternalValues(ws, address, ref values);
            }
        }

        protected void FillExternalValues(ExcelExternalWorksheet extWs, ExcelAddressBase address, ref List<object> values)
        {
            if (extWs != null)
            {
                for (int r = address.Start.Row; r <= address.End.Row; r++)
                {
                    for (int c = address.Start.Column; c <= address.End.Column; c++)
                    {
                        values.Add(extWs.CellValues[r, c].Value);
                    }
                }
            }
        }

        private void FillInternalValues(ExcelWorksheet ws, ExcelAddressBase address, ref List<object> values)
        {

            if (ws != null)
            {
                for (int r = address.Start.Row; r <= address.End.Row; r++)
                {
                    for (int c = address.Start.Column; c <= address.End.Column; c++)
                    {
                        values.Add(ws.Cells[r, c].Value);
                    }
                }
            }
        }

        public List<Transform> SeriesRenderItems { get; } = new List<Transform>();
        public List<Transform> ChartAreaRenderItems { get; } = new List<Transform>();
        /// <summary>
        /// How far the drawer's items may reach outside the plot area without being clipped.
        /// Excel draws a whole marker on a data point at the plot area edge.
        /// </summary>
        internal double SeriesClipMargin { get; set; } = 0D;
        internal static List<ChartTypeDrawer> Create(ChartRenderer svgChart)
        {
            var drawers = new List<ChartTypeDrawer>();
            foreach (var ct in svgChart.Chart.PlotArea.ChartTypes)
            {
                //3D bar, column, line and pie charts are rendered as their 2D counterparts.
                switch (global::OfficeOpenXml.Drawing.Renderer.Chart.ChartTypeFallback.GetRenderChartType(ct))
                {
                    case eChartType.Line:
                    case eChartType.LineMarkers:
                    case eChartType.LineStacked:
                    case eChartType.LineStacked100:
                    case eChartType.LineMarkersStacked:
                    case eChartType.LineMarkersStacked100:
                        drawers.Add(new LineChartTypeDrawer(svgChart, (ExcelLineChart)ct));
                        break;
                    case eChartType.ColumnClustered:
                    case eChartType.ColumnStacked:
                    case eChartType.ColumnStacked100:
                    case eChartType.BarClustered:
                    case eChartType.BarStacked:
                    case eChartType.BarStacked100:
                        drawers.Add(new BarColumnChartTypeDrawer(svgChart, (ExcelBarChart)ct));
                        break;
                    case eChartType.Pie:
                    case eChartType.PieExploded:
                        drawers.Add(new PieChartTypeDrawer(svgChart, (ExcelPieChart)ct));
                        break;
                    default:
                        throw new NotImplementedException($"No Svg support for Chart type {ct.ChartType} is implemented.");
                }
            }
            return drawers;
        }
        internal void SumSeries(List<List<object>> series)
        {
            for (var i = 1; i < series.Count; i++)
            {
                for (var j = 0; j < series[i].Count; j++)
                {
                    series[i][j] = ConvertUtil.GetValueDouble(series[i][j]) + ConvertUtil.GetValueDouble(series[i - 1][j]);
                }
            }
        }

        protected void CreateTrendlines(ExcelChart chartType, List<List<object>> xValues, List<List<object>> yValues)
        {
            var serieIndex = 0;
            var pa = ChartRenderer.Plotarea;
            foreach (ExcelChartSerie serie in chartType.Series)
            {
                if (serie.TrendLines.Count > 0)
                {
                    var xSerie = xValues[serieIndex];
                    var ySerie = yValues[serieIndex];
                    
                    foreach (var trendline in serie.TrendLines)
                    {
                        var tr = new ChartTrendlineRenderer(ChartRenderer, trendline, xSerie, ySerie, _chartType, serieIndex);
                        Trendlines.Add(tr);
                    }
                }
                serieIndex++;
            }
        }
        protected void CreateErrorBars(ExcelChart chartType, List<List<object>> xValues, List<List<object>> yValues)
        {
            if (!(chartType.IsTypeLine() || chartType.IsTypeColumn() || chartType.IsTypeBar())) return;

            var serieIndex = 0;
            foreach (ExcelChartSerieWithErrorBars serie in chartType.Series)
            {
                if (serie.HasErrorBars())
                {
                    var xSerie = xValues[serieIndex];
                    var ySerie = yValues[serieIndex];
                    ErrorBars = new ChartErrorBarRenderer(ChartRenderer, serie.ErrorBars, xSerie, ySerie, _chartType, serieIndex); 
                }
                serieIndex++;
            }
        }

        internal bool IsOnAxis(ExcelChartAxisStandard ax)
        {
            return _chartType.YAxis==ax || _chartType.XAxis==ax;
        }

        internal static void SetFillDataPoint(ExcelChart chart, ExcelChartStandardSerie cStandardSerie, int index, RenderItemStyle style, ExcelChartDataPoint dp, ExcelChartStyleEntry entry, int numDataPoints, UserSpaceSettings spaceSettings = UserSpaceSettings.UserSpaceOnUse_Object)
        {
            var legacyVariationCount = numDataPoints / 6;
            var theme = chart.GetRenderTheme();
            var color = GetVaryColor(theme, chart.StyleManager, index, legacyVariationCount, true);

            style.SetDrawingPropertiesFill(theme, dp.Fill.IsEmpty ? cStandardSerie.Fill : dp.Fill, entry?.FillReference.Color, spaceSettings, color);
            style.SetDrawingPropertiesBorder(theme, dp.Border.IsEmpty ? cStandardSerie.Border : dp.Border, entry?.BorderReference.Color, dp.Border.Fill.Style != eFillStyle.NoFill, () => Color.Transparent, 0.75);
        }
        /// <summary>
        /// Sets the effects (glow, shadow) and the top bevel of a data point, from the data point, the serie or the legacy chart style.
        /// </summary>
        /// <param name="useLegacyShadow">If false the default shadow of the legacy chart style is not applied. Excel draws no shadow on the legend keys.</param>
        internal static void SetEffects(ExcelChart chart, ExcelTheme theme, ExcelChartSerie serie, ExcelChartDataPoint dp, RenderItemStyle style, bool useLegacyShadow = true)
        {
            var effect = DefaultChartEffect.GetEffect(serie.Effect, dp?.Effect);
            if (effect != null)
            {
                style.SetDrawingPropertiesEffects(theme, effect);
            }
            else if (useLegacyShadow)
            {
                style.OuterShadowEffect = DefaultChartEffect.GetDefaultOuterShadow(chart, theme);
            }
            style.TopBevel = DefaultChartEffect.GetTopBevel(chart, theme, serie.ThreeD, dp?.ThreeD);
        }
        /// <summary>
        /// Sets the fill of a data point or serie. If there is no fill and no chart style part, 
        /// a legacy chart style with the intense effect uses the theme's intense fill with the data point color as placeholder color (phClr).
        /// </summary>
        private static void SetDataPointFill(ExcelChart chart, ExcelTheme theme, RenderItemStyle style, ExcelDrawingFill fill, ExcelDrawingColorManager styleReference, UserSpaceSettings spaceSettings, Color? color)
        {
            if (color.HasValue && (fill == null || fill.IsEmpty) && chart.StyleManager.Style == null)
            {
                var themeFill = DefaultChartEffect.GetDefaultFill(chart, theme);
                if (themeFill != null && themeFill.Style == eFillStyle.GradientFill)
                {
                    style.GradientFill = new DrawingRenderGradientFill(theme, themeFill.GradientFill, spaceSettings, color.Value);
                    style.FillType = FillType.GradientFill;
                    style.FillColor = null;
                    return;
                }
            }
            style.SetDrawingPropertiesFill(theme, fill, styleReference, spaceSettings, color);
        }
        internal static void SetFillSerie(ExcelChart chart, ExcelChart ct, ExcelChartStandardSerie cStandardSerie, int serieIndex, int index, RenderItemStyle style, int numValuesInSeries, UserSpaceSettings spaceSettings = UserSpaceSettings.UserSpaceOnUse_Object)
        {
            var isSingleSeries = ct.Series.Count == 1;
            var theme = chart.GetRenderTheme();
            var legacyVariationCount = numValuesInSeries / 6;
            if (ct.VaryColors)
            {
                var chartStyle =(int)chart.Style;
                //Get the color based on the index, if no style is set. Accent1, Accent2, Accent3...
                var color = ChartDrawingObject.GetLegacySeriesColor(theme, chart, index, numValuesInSeries) ?? GetVaryColor(theme, chart.StyleManager, index, legacyVariationCount, isSingleSeries);
                SetDataPointFill(chart, theme, style, cStandardSerie.Fill, chart.StyleManager.Style?.SeriesLine.FillReference.Color, spaceSettings, color);
            }
            else
            {
                legacyVariationCount = 0;
                //Legacy styles color a series by its c:idx, counted over the series of all chart types, as the line series do.
                var color = ChartDrawingObject.GetLegacySeriesColor(theme, chart, cStandardSerie.Index, ChartDrawingObject.GetLegacySeriesCount(chart)) ?? GetVaryColor(theme, chart.StyleManager, serieIndex, legacyVariationCount, isSingleSeries);
                //SetDataPointFill also applies the gradient of the legacy intense styles (rows 25-32 and 41-48).
                SetDataPointFill(chart, theme, style, cStandardSerie.Fill, chart.StyleManager.Style?.SeriesLine.FillReference.Color, spaceSettings, color);
            }
            var styleFormat = DefaultChartBorder.GetDefaulDataPoint2d(theme, chart, serieIndex);
            var serieBorder = cStandardSerie.Border;
            if (serieBorder.IsEmpty == false && serieBorder.Fill.IsEmpty && styleFormat.width <= 0)
            {
                //An a:ln without a fill (for example only a:prstDash) uses the color from the chart style. This style has no series outline, so draw none.
                serieBorder = null;
            }
            style.SetDrawingPropertiesBorder(theme, serieBorder, chart.StyleManager.Style?.SeriesLine.BorderReference.Color, cStandardSerie.Border.Fill.Style != eFillStyle.NoFill || styleFormat.width>0, () => styleFormat.color, 0.75);
        }

        internal static Color? GetVaryColor(ExcelTheme theme, ExcelChartStyleManager? styleManager, int index, int legacyVariationCount, bool isSingleSeries)
        {
            try
            {

                Color baseColor;
                var baseColorIndex = index % 6;

                ExcelChartColorsManager colorsManager = styleManager?.ColorsManager;
                if ((colorsManager == null || baseColorIndex >= colorsManager.Colors.Count))
                {
                    if (styleManager != null)
                    {
                        if(styleManager.Style != null)
                        {
                            //TODO: Check Chart.Style here. Only when THAT is set to None should the below line happen
                            baseColor = theme.ColorScheme.GetColorByEnum(eSchemeColor.Accent1 + baseColorIndex).GetColor();
                        }
                        else
                        {
                            baseColor = theme.ColorScheme.GetColorByEnum(eSchemeColor.Accent1 + baseColorIndex).GetColor();
                        }
                    }
                    else
                    {
                        baseColor = DefaultDataPointPatterns.FallBackColors[baseColorIndex];
                    }
                }
                else
                {
                    baseColor = colorsManager.Colors[baseColorIndex].GetColor();
                }

                var variationIndex = index / 6;
                if ((variationIndex == 0 || legacyVariationCount == 0) && styleManager != null)
                {
                    return baseColor;
                }
                else
                {
                    ExcelColorTransformCollection variation;
                    if (colorsManager == null)
                    {
                        if (styleManager == null /*|| styleManager.Style == null*/)
                        {
                            var variations = ExcelColorTransformCollection.GetLegacyDefaultPattern2(legacyVariationCount);
                            variation = variations[variationIndex % variations.Count];
                        }
                        else
                        {
                            var variations = ExcelColorTransformCollection.GetDefault();
                            variation = variations[variationIndex % variations.Count];
                        }
                    }
                    else
                    {
                        if (colorsManager.Variations.Count == 0)
                        {
                            return baseColor;
                        }

                        int colorCount = -1;

                        if (colorsManager.Variations.Count > colorsManager.Colors.Count)
                        {
                            colorCount = colorsManager.Colors.Count;
                        }
                        else
                        {
                            colorCount = colorsManager.Variations.Count;
                        }

                        variation = colorsManager.Colors[variationIndex % colorCount].Transforms;
                    }
                    return OfficeOpenXml.Utils.TypeConversion.ColorConverter.ApplyTransforms(baseColor, variation);
                }
            }
            catch(Exception ex) 
            {
                throw new SystemException($"{ex.Message}", ex);
            }
        }
        protected double GetAxisBaseY(ChartAxisRenderer catAx, ChartAxisRenderer valAx)
        {

            if (catAx.Axis.Crosses == eCrosses.AutoZero)
            {
                if(catAx.Axis.CrossesAt.HasValue)
                {
                    var cv = catAx.Axis.CrossesAt.Value;
                    if (cv < valAx.Min) cv = valAx.Min;
                    if (cv > valAx.Max) cv = valAx.Max;
                    
                    return valAx.GetPositionInPlotarea(cv, true);
                }
                else
                {
                    return valAx.GetPositionInPlotarea(valAx.Min <= 0 ? 0D : valAx.Min, true);
                }
            }
            else if (catAx.Axis.Crosses == eCrosses.Min)
            {
                return valAx.GetPositionInPlotarea(valAx.Min, true);
            }
            else
            {
                return valAx.GetPositionInPlotarea(valAx.Max, true);
            }
        }
    }
}
