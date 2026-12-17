using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.Export.ImageRenderer.Svg.Chart;
using EPPlus.Export.Utils;
using EPPlus.Graphics;
using EPPlusImageRenderer;
using EPPlusImageRenderer.RenderItems;
using EPPlusImageRenderer.Svg;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Renderer.TextBox;
using OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Text;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Utils.EnumUtils;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OfficeOpenXml.Drawing.Renderer.Chart
{
    internal static class LegendIconRenderer
    {
        /// <summary>
        /// The fill for the key texts. Uses the chart font when the chart has no legend, for example for the keys in a data table.
        /// </summary>
        private static OfficeOpenXml.Drawing.ExcelDrawingFill GetKeyTextFill(ChartRenderer chart)
        {
            return chart.Chart.HasLegend ? chart.Chart.Legend.Font.Fill : chart.Chart.Font.Fill;
        }
        const float MarginIconText = 1.5f;
        const float MarginHeight = 7.5f;
        const float LineLength = 21;
        const float MinBarLength = 4;
        const float MinPieLength = 5.25f;

        internal static void SetBarLegendSingle<T>(ChartRenderer chart, T parent, double entryWidth, double entryHeight, double maxIconLength) where T : ChartDrawingObjectWithBackground, ILegendKeyContainer
        {
            var ct = chart.Chart.PlotArea.ChartTypes[0];
            var s = ct.Series[0];
            var series = ct.Series[0];
            var catSeries = series.XSeries;
            var catValues = DrawingExtensions.LoadSeriesValues(ct, catSeries, series.NumberLiteralsX, series.StringLiteralsX);

            var valValues = DrawingExtensions.LoadSeriesValues(ct, s.Series, s.NumberLiteralsY, s.StringLiteralsY);

            if (catValues == null || catValues.Count == 0)
            {
                //Blank cat series. Add blank cat
                catValues = new List<object>();
                catValues.Add("");
                parent.Rectangle.Height = entryHeight + MarginHeight;
            }

            var index = 0;
            DrawingLegendSerie pSls = null;

            foreach (var cv in catValues)
            {
                var sls = new DrawingLegendSerie();
                var bs = (ExcelBarChartSerie)s;
                var tm = parent.SeriesHeadersMeasure[index];
                var si = LegendIconRenderer.GetBarSeriesIcon(chart, ct, parent, bs, pSls, entryWidth, entryHeight, 0, index);
                sls.SeriesIcon = si;

                var tbLeft = si.Left + maxIconLength + MarginIconText;
                var tbTop = si.Top - (entryHeight - si.Height) / 2;
                double tbWidth;

                tbWidth = GetTextBoxWidth(parent, tbLeft);

                var tbHeight = tm.Height;
                sls.Textbox = new DrawingTextBody(parent.RenderContext, chart.Chart, parent.Rectangle, DefaultFonts2007Style.Legend, tbLeft, tbTop, tbWidth, tbHeight, false, true);
                sls.Textbox.Style.SetDrawingPropertiesFill(chart.Theme, GetKeyTextFill(chart), chart.Chart.StyleManager.Style?.Legend.FontReference.Color, UserSpaceSettings.UserSpaceOnUse_Global, chart.InbuiltStyleFontColor);
                //sls.Textbox.Bounds.Left = si.Bottom + MarginIconText;

                var headerText = cv.ToString();

                ExcelDrawingParagraph p=null;
                if (parent is ChartLegendRenderer)
                {
                    var entry = chart.Chart.Legend.Entries.FirstOrDefault(x => x.Index == index);
                    if (entry == null || entry.Font.IsEmpty)
                    {
                        p = chart.Chart.Legend.TextBody.Paragraphs.FirstOrDefault();
                    }
                    else
                    {
                        p = entry.TextBody.Paragraphs.FirstOrDefault();
                    }
                }
                else if (parent is ChartDataTableRenderer)
                {
                    if(chart.Chart.PlotArea.DataTable.TextBody.Paragraphs.Any())
                    {
                        p = chart.Chart.PlotArea.DataTable.TextBody.Paragraphs.FirstOrDefault();
                    }
                }

                if(p==null)
                {
                    sls.Textbox.AddParagraph(headerText);
                }
                else
                {
                    sls.Textbox.ImportParagraph(p, 0, headerText);
                }
                parent.SeriesIcon.Add(sls);
                pSls = sls;
                index++;
            }
        }

        internal static void SetBarLegend<T>(ChartRenderer chart, T parent, ExcelChart ct, int index, DrawingLegendSerie pSls, ExcelChartSerie s, DrawingLegendSerie sls, double entryWidth, double entryHeight, double maxIconLength) where T : ChartDrawingObjectWithBackground, ILegendKeyContainer
        {
            var bs = (ExcelBarChartSerie)s;
            var tm = parent.SeriesHeadersMeasure[index];
            var si = GetBarSeriesIcon(chart, ct, parent, bs, pSls, entryWidth, entryHeight, index, -1);
            sls.SeriesIcon = si;

            var tbLeft = si.Left + (IsHorizontalLegend(parent) ? si.Width : maxIconLength) + MarginIconText;
            var tbTop = si.Top - (entryHeight - si.Height) / 2;
            double tbWidth;

            tbWidth = GetTextBoxWidth(parent, tbLeft);

            var tbHeight = tm.Height;
            sls.Textbox = new DrawingTextBody(parent.RenderContext, chart.Chart, parent.Rectangle, DefaultFonts2007Style.Legend, tbLeft, tbTop, tbWidth, tbHeight, false, true);
            sls.Textbox.Style.SetDrawingPropertiesFill(chart.Theme, GetKeyTextFill(chart), chart.Chart.StyleManager.Style?.Legend.FontReference.Color, UserSpaceSettings.UserSpaceOnUse_Global, chart.InbuiltStyleFontColor);

            var headerText = s.GetHeaderText(index);
            if (chart.Chart.HasLegend)
            {
                var entry = parent.Chart.Legend.Entries.FirstOrDefault(x => x.Index == index);
                if (entry == null || entry.Font.IsEmpty)
                {
                    if (chart.Chart.Legend.TextBody.Paragraphs.Count == 0)
                    {
                        sls.Textbox.AddParagraph(headerText);
                    }
                    else
                    {
                        sls.Textbox.ImportParagraph(chart.Chart.Legend.TextBody.Paragraphs.First(), 0, headerText);
                    }
                }
                else
                {
                    sls.Textbox.ImportParagraph(entry.TextBody.Paragraphs.FirstOrDefault(), 0, headerText);
                }
            }
            else
            {
                if(parent.TextBody.Paragraphs.Count>0)
                {
                    sls.Textbox.ImportParagraph(parent.TextBody.Paragraphs[0],0, headerText);
                }
                else
                {
                    sls.Textbox.AddParagraph(headerText);
                }
            }
        }

        internal static void SetLineLegend<T>(ChartRenderer chart, T parent, ExcelChart ct, int index, DrawingLegendSerie pSls, ExcelChartSerie s, DrawingLegendSerie sls, double entryWidth, double entryHeight, double maxIconLength, double lineLength = LineLength) where T : ChartDrawingObjectWithBackground, ILegendKeyContainer
        {
            var ls = (ExcelLineChartSerie)s;

            var numSeries = ct.Series.Count() == 1 ? s.NumberOfItems : ct.Series.Count();
            var si = GetLineSeriesIcon(chart, parent, ls, pSls, entryWidth, entryHeight, numSeries, lineLength);
            sls.SeriesIcon = si;

            var tbLeft = si.X1 + (IsHorizontalLegend(parent) ? si.X2 - si.X1 : maxIconLength) + MarginIconText;
            var tbTop = si.Y2 - entryHeight * 0.5;
            var tbWidth = GetTextBoxWidth(parent, tbLeft);

            var tbHeight = entryHeight;
            sls.Textbox = new DrawingTextBody(parent.RenderContext, chart.Chart, parent.Rectangle, DefaultFonts2007Style.Legend, tbLeft, tbTop, tbWidth, tbHeight, false, true);
            sls.Textbox.Style.SetDrawingPropertiesFill(chart.Theme, GetKeyTextFill(chart), chart.Chart.StyleManager.Style?.Legend.FontReference.Color, UserSpaceSettings.UserSpaceOnUse_Global, chart.InbuiltStyleFontColor);
            var headerText = s.GetHeaderText(index);
            var entry = parent.Entries?.FirstOrDefault(x => x.Index == index);
            if (entry == null || entry.Font.IsEmpty)
            {
                if (parent.TextBody.Paragraphs.Count > 0)
                {
                    sls.Textbox.ImportParagraph(parent.TextBody.Paragraphs.FirstOrDefault(), 0, headerText);
                }
                else
                {
                    sls.Textbox.AddParagraph(headerText);
                }   
            }
            else
            {
                //sls.Textbox.AddText(s.GetHeaderText(), entry.Font);
                sls.Textbox.ImportParagraph(entry.TextBody.Paragraphs.FirstOrDefault(), 0, headerText);
            }

            if ((chart.Chart.HasTypeMarker || ls.Marker.Style != eMarkerStyle.None) && !(ls.Marker.IsEmpty==false && ls.Marker.Style == eMarkerStyle.None))
            {
                var l = sls.SeriesIcon as LineRenderItem;
                var x = l.X1 + (l.X2 - l.X1) / 2;
                var y = l.Y1;
                if (!(double.IsNaN(x) || double.IsNaN(y)))
                {
                    sls.MarkerIcon = LineMarkerHelper.GetMarkerItem(chart, ls, ls.Marker, x, y, true, index);
                    if (ls.Marker.Style == eMarkerStyle.Plus || ls.Marker.Style == eMarkerStyle.X || ls.Marker.Style == eMarkerStyle.Star)
                    {
                        if (ls.Marker.Fill.IsEmpty)
                        {
                            sls.MarkerBackground = null;
                        }
                        else
                        {
                            sls.MarkerBackground = LineMarkerHelper.GetMarkerBackground(chart, ls, x, y, true);
                        }
                        if (ls.Marker.Border.IsEmpty)
                        {
                            sls.MarkerIcon.Style.SetDrawingPropertiesBorder(chart.Theme, ls.Border, chart.Chart.StyleManager.Style?.DataPointMarker.BorderReference.Color, true, () => ChartDrawingObject.GetLegacySeriesColor(chart.Theme, chart.Chart, ls.Index, ChartDrawingObject.GetLegacySeriesCount(chart.Chart)) ?? ChartTypeDrawer.GetVaryColor(chart.Theme, chart.Chart.StyleManager, index, s.NumberOfItems, numSeries == 1), 0.75d);
                        }
                    }
                }
            }
        }
        internal static void SetPieLegend<T>(ChartRenderer chart, T parent, ExcelChart ct, int index, DrawingLegendSerie pSls, ExcelChartSerie s, DrawingLegendSerie sls, double entryWidth, double entryHeight, double maxIconLength, string defaultTextColor) where T : ChartDrawingObjectWithBackground, ILegendKeyContainer
        {
            var ps = (ExcelPieChartSerie)s;
            pSls = null;

            //Pie chart only cares about series 0
            var series = ct.Series[0];
            var catSeries = series.XSeries;
            var catValues = DrawingExtensions.LoadSeriesValues(ct, catSeries, series.NumberLiteralsX, series.StringLiteralsX);

            //Excel fallsback to index + 1 if no literals and no series 
            if (catValues == null)
            {
                catValues = new List<Object>();
                foreach (var dp in ps.DataPoints)
                {
                    catValues.Add($"{dp.Index + 1}");
                }
            }

            parent.TextBody.GetInsetsOrDefaults(out double lDefMargin, out double tDefMarg, out double rDefMargin, out double bDefMarg);

            var widestEntry = entryWidth;

            double lastWidth = 0d;
            double totalWidth = 0d;

            double firstIconWidth = 0d;

            for (int i = 0; i < catValues.Count; i++)
            {
                var tm = parent.SeriesHeadersMeasure[index + i];
                //Step 1: Retrieve Icon

                var si = GetPieSeriesIcon(chart, ct, parent, ps, pSls, lastWidth, entryHeight, i);
                //The si-width is used as left margin for each entry seemingly
                //si.Left += (si.BorderWidth ?? 0d)*2d;
                if (si.Left < 4.5d)
                {
                    si.Left = 4.5d;
                }

                if (i == 0)
                {
                    firstIconWidth = si.Width;
                }
                sls = new DrawingLegendSerie();
                var tbLeft = si.Left + si.Width + MarginIconText + (si.Style.BorderWidth ?? 0d);
                var tbTop = si.Top - ((entryHeight + MarginIconText) / 2);

                double tbWidth;

                if (i != catValues.Count - 1)
                {
                    tbWidth = parent.Rectangle.Width - tbLeft;
                }
                else
                {
                    tbWidth = parent.Rectangle.Width;
                }

                var tbHeight = tm.Height;
                sls.Textbox = new DrawingTextBody(parent.RenderContext, chart.Chart, parent.Rectangle, DefaultFonts2007Style.Legend, tbLeft, tbTop, tbWidth, tbHeight, false, true);
                sls.Textbox.Style.SetDrawingPropertiesFill(chart.Theme, GetKeyTextFill(chart), chart.Chart.StyleManager.Style?.Legend.FontReference.Color, UserSpaceSettings.UserSpaceOnUse_Global, chart.InbuiltStyleFontColor);

                if (parent.TextBody.HasParagraphs && (parent.TextBody.Paragraphs.Any()))
                {
                    sls.Textbox.ImportParagraph(parent.TextBody.Paragraphs.FirstOrDefault(), 0, catValues[i].ToString());
                }
                else
                {
                    sls.Textbox.AddParagraph(catValues[i].ToString());
                }

                //si.Left += sls.Textbox.LeftMargin;

                sls.SeriesIcon = si;
                sls.Textbox.RecalculateParagraphs();

                tbWidth = sls.Textbox.Width + rDefMargin; /*+ lDefMargin + rDefMargin;*/

                lastWidth = tbWidth + si.Width - (si.Style.BorderWidth ?? 0d);

                totalWidth += tbWidth + si.Width + (si.Style.BorderWidth ?? 0d) + MarginIconText;

                if (i >= 0 && ps.DataPoints.ContainsKey(i))
                {
                    var dp = ps.DataPoints[i];
                    ChartTypeDrawer.SetFillDataPoint(chart.Chart, ps, i, sls.SeriesIcon.Style, dp, chart.Chart.StyleManager.Style?.SeriesLine, s.NumberOfItems);
                }
                else
                {
                    ChartTypeDrawer.SetFillSerie(chart.Chart, ct, ps, 0, i, sls.SeriesIcon.Style, s.NumberOfItems);
                }

                parent.SeriesIcon.Add(sls);
                pSls = sls;
            }

            foreach (var icon in parent.SeriesIcon)
            {
                icon.SeriesIcon.Top = icon.SeriesIcon.Top - ((entryHeight) / 4);
            }
            var position = chart.Chart.Legend.Position;
            if (position == eLegendPosition.Top || position == eLegendPosition.Bottom)
            {
                LayoutHorizontalLegend(chart, parent, entryHeight, position);
            }
            pSls = null;
            sls = null;
        }

        /// <summary>
        /// The smallest space between the end of a legend entry text and the next legend key in a horizontal legend.
        /// Excel shrinks the space towards this before it wraps the entries to a new row. Calibrated against Excel.
        /// </summary>
        const double MinHorizontalEntrySpacing = 1.75;
        /// <summary>
        /// Lays out the entries of a top or bottom legend in rows. Each entry is as wide as its own text, as in Excel.
        /// The space between entries is half the font size (<see cref="ILegendKeyContainer.MarginItemsWidth"/>), as in Excel.
        /// If a row does not fit, the space is reduced down to <see cref="MinHorizontalEntrySpacing"/>, and the entries that still do not fit start a new row.
        /// The legend rectangle gets the size of the rows, so the legend stays within the chart and the plot area leaves room for it.
        /// </summary>
        private static void LayoutHorizontalLegend<T>(ChartRenderer chart, T parent, double entryHeight, eLegendPosition position) where T : ChartDrawingObjectWithBackground, ILegendKeyContainer
        {
            var entries = parent.SeriesIcon;
            var count = entries.Count;
            if (count == 0) return;

            var first = entries[0];
            var iconToText = first.Textbox.Left - first.SeriesIcon.Left;
            var iconTop = first.SeriesIcon.Top;
            var textTop = first.Textbox.Top;
            var available = parent.MaxWidth - parent.LeftMargin - parent.RightMargin;
            var rowStep = entryHeight * 1.25;

            var spacing = Math.Max(parent.MarginItemsWidth, MinHorizontalEntrySpacing);

            //Split the entries in rows, using the smallest spacing. The text boxes are auto sized, so the width is the width of the rendered text.
            var widths = entries.Select(e => iconToText + e.Textbox.Width).ToList();
            var rows = new List<List<int>>() { new List<int>() };
            var rowWidth = 0D;
            for (int i = 0; i < count; i++)
            {
                var current = rows[rows.Count - 1];
                var needed = current.Count == 0 ? widths[i] : rowWidth + MinHorizontalEntrySpacing + widths[i];
                if (current.Count > 0 && needed > available)
                {
                    current = new List<int>();
                    rows.Add(current);
                    needed = widths[i];
                }
                current.Add(i);
                rowWidth = needed;
            }

            //Place the entries. Each row uses the full spacing if it fits, otherwise the spacing that makes the row fit.
            var widest = 0D;
            for (int row = 0; row < rows.Count; row++)
            {
                var r = rows[row];
                var sumWidths = r.Sum(ix => widths[ix]);
                var rowSpacing = r.Count > 1 ? Math.Max(MinHorizontalEntrySpacing, Math.Min(spacing, (available - sumWidths) / (r.Count - 1))) : 0D;
                var x = 0D;
                foreach (var ix in r)
                {
                    var e = entries[ix];
                    e.SeriesIcon.Left = parent.LeftMargin + x;
                    e.SeriesIcon.Top = iconTop + row * rowStep;
                    e.Textbox.Left = e.SeriesIcon.Left + iconToText;
                    e.Textbox.Top = textTop + row * rowStep;
                    x += widths[ix] + rowSpacing;
                }
                widest = Math.Max(widest, x - rowSpacing);
            }
            var lastRow = rows.Count - 1;

            parent.Rectangle.Width = parent.LeftMargin + widest + parent.RightMargin;
            parent.Rectangle.Height = parent.TopMargin + entryHeight + lastRow * rowStep + parent.BottomMargin;
            parent.Rectangle.Left = (chart.ChartArea.Rectangle.Width - parent.Rectangle.Width) / 2d;
            if (position == eLegendPosition.Bottom)
            {
                parent.Rectangle.Top = chart.ChartArea.Rectangle.Height - parent.Rectangle.Height - parent.BottomMargin - parent.TopMargin;
            }
        }

        internal static LineRenderItem GetLineSeriesIcon<T>(ChartRenderer chart, T parent, ExcelChartStandardSerie cStandardSerie, DrawingLegendSerie pSls, double entryWidth, double entryHeight, int numSeries, double lineLength = LineLength) where T : ChartDrawingObjectWithBackground, ILegendKeyContainer
        {
            var line = new LineRenderItem(parent.Rectangle);
            //Default style is NoLine NoFill
            var totalVariations = numSeries == 1 ? cStandardSerie.NumberOfItems : numSeries;
            totalVariations = totalVariations / 6;

            line.Style.SetDrawingPropertiesBorder(chart.Theme, cStandardSerie.Border, chart.Chart.StyleManager.Style?.SeriesLine.BorderReference.Color, cStandardSerie.Border.IsEmpty || cStandardSerie.Border.Fill.Style != eFillStyle.NoFill, () => ChartDrawingObject.GetLegacySeriesColor(chart.Theme, chart.Chart, cStandardSerie.Index, ChartDrawingObject.GetLegacySeriesCount(chart.Chart)) ?? ChartTypeDrawer.GetVaryColor(chart.Theme, chart.Chart.StyleManager, cStandardSerie.Index, totalVariations, numSeries == 1), ChartDrawingObject.GetLegacyLegendLineWidth((int)chart.Chart.Style));
            ChartTypeFallback.ApplyLine3DRibbonColor(line.Style, chart.Theme, cStandardSerie._chart, cStandardSerie);
            double iconTop = 0, iconLeft = 0;
            pSls?.GetIconTopLeft(out iconTop, out iconLeft);

            GetItemPosition(chart, parent, pSls, entryWidth, entryHeight, iconLeft, pSls?.GetIconCenterY() ?? 0D, out double x, out double y);

            line.X1 = x;
            line.X2 = x + lineLength;
            line.Y1 = y;
            line.Y2 = y;
            line.Style.LineCap = LineCap.Round;

            return line;
        }


        internal static RectRenderItem GetBarSeriesIcon<T>(ChartRenderer chart, ExcelChart ct, T parent, ExcelBarChartSerie chartSerie, DrawingLegendSerie pSls, double entryWidth, double entryHeight, int serieIndex, int index) where T : ChartDrawingObjectWithBackground, ILegendKeyContainer
        {
            var item = new RectRenderItem(parent.Rectangle);
            var iconHeight = GetIconLength(ct, entryHeight, false);
            //var icon = pSls?.SeriesIcon as RectRenderItem;
            double iconTop = 0, iconLeft = 0;
            pSls?.GetIconTopLeft(out iconTop, out iconLeft);

            GetItemPosition(chart, parent, pSls, entryWidth, entryHeight, iconLeft, pSls?.GetIconCenterY() ?? 0D, out double x, out double y);

            item.Style.LineCap = LineCap.Round;
            item.Left = x;
            if (pSls != null && (chart.Chart.Legend.Position == eLegendPosition.Left || chart.Chart.Legend.Position == eLegendPosition.Right))
            {
                item.Top = y - iconHeight / 2d;
            }
            else
            {
                item.Top = y - iconHeight / 2d;
            }
            //item.Top = y;
            item.Width = iconHeight;
            item.Height = iconHeight;

            if (index >= 0 && chartSerie.DataPoints.ContainsKey(index))
            {
                var dp = chartSerie.DataPoints[index];
                ChartTypeDrawer.SetFillDataPoint(chart.Chart, chartSerie, index, item.Style, dp, chart.Chart.StyleManager.Style?.SeriesLine, chartSerie.NumberOfItems);
            }
            else
            {
                ChartTypeDrawer.SetFillSerie(chart.Chart, ct, chartSerie, serieIndex, index, item.Style, chartSerie.NumberOfItems);
            }
            ChartTypeDrawer.SetEffects(chart.Chart, chart.Theme, chartSerie, index >= 0 && chartSerie.DataPoints.ContainsKey(index) ? chartSerie.DataPoints[index] : null, item.Style, false);

            return item;
        }
        internal static LineRenderItem GetTrendLineSeriesIcon<T>(ChartRenderer chart, ExcelChart ct, T parent, ExcelChartTrendline tl, DrawingLegendSerie pSls, double entryWidth, double entryHeight) where T : ChartDrawingObjectWithBackground, ILegendKeyContainer
        {
            var line = new LineRenderItem(parent.Rectangle);
            line.Style.SetDrawingPropertiesFill(chart.Theme, tl.Fill, chart.Chart.StyleManager.Style?.Trendline.FillReference.Color, UserSpaceSettings.UserSpaceOnUse_Global, parent.DefaultFillColor);
            //Default is actually NoLine
            line.Style.SetDrawingPropertiesBorder(chart.Theme, tl.Border, chart.Chart.StyleManager.Style?.Trendline.BorderReference.Color, true, () => ChartTrendlineRenderer.GetTrendlineColor(chart, true), 0.75);
            double iconTop = 0, iconLeft = 0;
            pSls?.GetIconTopLeft(out iconTop, out iconLeft);

            GetItemPosition(chart, parent, pSls, entryWidth, entryHeight, iconLeft, pSls?.GetIconCenterY() ?? 0D, out double x, out double y);

            line.X1 = x;
            line.Y1 = y;
            line.X2 = x + LineLength;
            line.Y2 = y;
            line.Style.LineCap = LineCap.Round;

            return line;
        }

        internal static RectRenderItem GetPieSeriesIcon<T>(ChartRenderer chart, ExcelChart ct, T parent, ExcelPieChartSerie pcS, DrawingLegendSerie pSls, double entryWidth, double entryHeight, int i) where T : ChartDrawingObjectWithBackground, ILegendKeyContainer
        {
            var item = new RectRenderItem(parent.Rectangle);

            var iconHeight = GetIconLength(ct, entryHeight, false);
            var icon = pSls?.SeriesIcon as RectRenderItem;

            GetItemPosition(chart, parent, pSls, entryWidth, entryHeight, icon?.Left ?? 0D, icon?.Top ?? 0D, out double x, out double y);

            item.Style.LineCap = LineCap.Round;
            item.Left = x;
            if (pSls != null && (chart.Chart.Legend.Position == eLegendPosition.Left || chart.Chart.Legend.Position == eLegendPosition.Right))
            {
                item.Top = y - (iconHeight / 2d);
            }
            else
            {
                item.Top = y;
            }

            double borderWidth = pcS.Border.Width;

            if (pcS.DataPoints != null && pcS.DataPoints.Count != 0 && pcS.DataPoints.ContainsKey(i))
            {
                if (borderWidth < pcS.DataPoints[i].Border.Width)
                {
                    borderWidth = pcS.DataPoints[i].Border.Width;
                }
            }

            //item.Top = y;
            item.Width = iconHeight;
            item.Height = iconHeight;

            item.Style.SetDrawingPropertiesFill(chart.Theme, pcS.Fill, chart.Chart.StyleManager.Style?.SeriesLine.FillReference.Color);
            item.Style.SetDrawingPropertiesBorder(chart.Theme, pcS.Border, chart.Chart.StyleManager.Style?.SeriesLine.BorderReference.Color, pcS.Border.Fill.Style != eFillStyle.NoFill, () => parent.DefaultBorderColor, 1.5d);

            return item;
        }

        internal static double GetIconLength(ExcelChart c, double highestText, bool includeTrendlines)
        {
            if(includeTrendlines && c is ExcelChartStandard cs)
            {
                if(cs.Series.Any(x=>x.TrendLines.Count>0))
                {
                    return LineLength;
                }
            }
            return c.IsTypeLine() ? LineLength : Math.Max(MinBarLength, highestText * 0.4);
        }

        /// <summary>
        /// The width available for the text of a legend entry starting at <paramref name="tbLeft"/>.
        /// The rectangle of a top or bottom legend is only an estimate made with the widest entry before the entries are placed,
        /// and it is resized to the entries afterwards, so the text may use the full width a legend can get.
        /// Otherwise an entry placed at the end of a row wraps its text, as "Operating expenses" did.
        /// </summary>
        internal static double GetTextBoxWidth<T>(T parent, double tbLeft) where T : ChartDrawingObjectWithBackground, ILegendKeyContainer
        {
            if (IsHorizontalLegend(parent))
            {
                return Math.Max(parent.MaxWidth - parent.RightMargin, parent.Rectangle.Width) - tbLeft;
            }
            return parent.Rectangle.Width - tbLeft;
        }

        private static bool IsHorizontalLegend(ILegendKeyContainer parent)
        {
            return parent.Position == eLegendPosition.Top || parent.Position == eLegendPosition.Bottom;
        }

        private static double GetItemPosition<T>(ChartRenderer chart, T parent, DrawingLegendSerie pSls, double entryWidth, double entryHeight, double iconLeft, double iconCenter, out double x, out double y) where T : ChartDrawingObjectWithBackground, ILegendKeyContainer
        {
            var topOffset = 0D;
            if (parent.Position == eLegendPosition.Top ||
               parent.Position == eLegendPosition.Bottom)
            {
                //Each entry is as wide as its own key and text, so the next entry starts after the text of the previous one.
                //The width of this entry's text is not known yet, so the widest entry is used to decide if it wraps.
                var nextLeft = pSls?.Textbox == null ? iconLeft + entryWidth + parent.MarginItemsWidth : pSls.TextRight + parent.MarginItemsWidth;
                if (pSls != null && nextLeft + entryWidth + parent.RightMargin > parent.MaxWidth)
                {
                    topOffset += entryHeight * 1.25;
                    x = parent.LeftMargin;
                }
                else
                {
                    if (pSls == null)
                    {
                        x = (float)parent.LeftMargin;
                    }
                    else
                    {
                        x = nextLeft;
                    }
                }

                if (pSls == null)
                {
                    y = parent.TopMargin + entryHeight / 2;
                }
                else
                {
                    y = iconCenter + topOffset;
                }


            }
            else
            {
                if (pSls == null)
                {
                    y = parent.TopMargin + entryHeight / 2;
                }
                else
                {
                    y = iconCenter + entryHeight * 1.5;
                }
                x = parent.LeftMargin;

            }

            return topOffset;
        }

        private static ExcelChartDataPointCollection GetDataPointsFromSeries(ExcelChartStandardSerie s)
        {
            if(s is ExcelPieChartSerie ps)
            {
                return ps.DataPoints;
            }
            else
            {
                try
                {
                    var bs = (ExcelBarChartSerie)s;
                    return bs.DataPoints;
                }
                catch (Exception ex)
                {
                    throw new InvalidCastException("File:LegendIconRenderer.cs Method:GetDataPointsFromSeries. " +
                        "Likely failing to cast a ExcelChartStandardSerie to barChartSerie. " +
                        "Add new option instead.", ex);
                }
            }
        }

        internal static RenderItem GetSeriesIcon(ChartRenderer chartRenderer, BoundingBox parentItem, ExcelChartStandardSerie s, int index, double entryHeight)
        {
            const float MarginExtra = 1.5f;
            const float DefaultStrokeWidth = 0.75f;

            var theme = s._chart.GetRenderTheme();

            if(s._chart.IsTypeLine())
            {
                var item = new LineRenderItem(parentItem);
                item.Style.SetDrawingPropertiesFill(theme, s.Fill, chartRenderer.Chart.StyleManager.Style.SeriesLine.FillReference.Color, UserSpaceSettings.ObjectBoundingBox);
                item.Style.SetDrawingPropertiesBorder(theme, s.Border, chartRenderer.Chart.StyleManager.Style.SeriesLine.BorderReference.Color, s.Border.Fill.Style != eFillStyle.NoFill, null, DefaultStrokeWidth, UserSpaceSettings.ObjectBoundingBox);

                float y = (float)parentItem.Top + MarginExtra;
                float x = 0;
                item.X1 = x;
                item.Y1 = y;
                item.X2 = x + (LineLength - (float)item.Style.BorderWidth);
                item.Y2 = y;
                item.Style.LineCap = LineCap.Round;
                return item;
            }
            else
            {
                var item = new RectRenderItem(parentItem);
                var iconHeight = GetIconLength(chartRenderer.Chart, entryHeight, false);
                item.Width = iconHeight;
                item.Height = iconHeight;
                var chart = chartRenderer.Chart;

                var dataPoints = GetDataPointsFromSeries(s);

                if (index >= 0 && dataPoints.ContainsKey(index))
                {
                    var dp = dataPoints[index];
                    ChartTypeDrawer.SetFillDataPoint(chart, s, index, item.Style, dp, chart.StyleManager.Style?.SeriesLine, s.NumberOfItems);
                }
                else
                {
                    ChartTypeDrawer.SetFillSerie(chart, s._chart, s, index, index, item.Style, s.NumberOfItems);
                }

                return item;
            }


        }

    }
}
