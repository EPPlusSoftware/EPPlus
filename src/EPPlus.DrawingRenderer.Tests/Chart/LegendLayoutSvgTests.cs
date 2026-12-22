/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  22/12/2026         EPPlus Software AB           Left and right legend layout
 *************************************************************************************************/
using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using EPPlus.Fonts.OpenType;
using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;

namespace EPPlus.DrawingRenderer.Tests.Chart
{
    /// <summary>
    /// Right legends with long series names, compared with Excel. See the LongNames sheet of LegendGap_EPPlus.xlsx (LegendGapCalibrationTests).
    /// </summary>
    [TestClass]
    public class LegendLayoutSvgTests : SvgRenderTestBase
    {
        const string LongName = "Series 1 with a longer name";
        const string VeryLongName = "Series 1 with a much longer name than the other";

        /// <summary>
        /// An entry whose text wraps is higher than the other entries. It was dropped from the legend, or overlapped the next entry.
        /// Bar charts list the series in reverse order, so the long entry is the last one.
        /// </summary>
        [TestMethod]
        [DataRow(eBarChartType.BarClustered, 600, LongName)]
        [DataRow(eBarChartType.BarClustered, 600, VeryLongName)]
        [DataRow(eBarChartType.BarClustered, 400, VeryLongName)]
        [DataRow(eBarChartType.ColumnClustered, 600, LongName)]
        [DataRow(eBarChartType.ColumnClustered, 400, VeryLongName)]
        public void LongSeriesName_RightLegend_ShowsAllEntries(eBarChartType type, int width, string name)
        {
            var context = $"{type}/{width}/{name}";
            var legend = RenderLegend(type, width, name, context);
            var text = string.Join(" ", legend.Descendants().Where(x => x.Name.LocalName == "tspan").Select(x => x.Value));

            StringAssert.Contains(text, "Series 2", $"[{context}] The legend has no entry for Series 2.");
            foreach (var word in name.Split(' '))
            {
                StringAssert.Contains(text, word, $"[{context}] The legend text is missing \"{word}\" of the first series name.");
            }
        }

        /// <summary>
        /// The legend entries are stacked in rows as high as the highest entry, as in Excel, so a wrapped name does not overlap the next entry.
        /// </summary>
        [TestMethod]
        [DataRow(eBarChartType.BarClustered, 400, VeryLongName)]
        [DataRow(eBarChartType.ColumnClustered, 400, VeryLongName)]
        public void WrappedSeriesName_RightLegend_EntriesDoNotOverlap(eBarChartType type, int width, string name)
        {
            var context = $"{type}/{width}/{name}";
            var legend = RenderLegend(type, width, name, context);
            //The text of each entry, with its top in legend coordinates. An entry that was moved has a LegendEntry group of its own.
            var texts = legend.Descendants().Where(x => x.Name.LocalName == "g" && (string?)x.Attribute("data-name") == "Textbody")
                .Select(t =>
                {
                    var entry = t.Ancestors().FirstOrDefault(a => (string?)a.Attribute("data-name") == "LegendEntry");
                    var top = GetTranslateY(t) + (entry == null ? 0D : GetTranslateY(entry));
                    var lines = t.Descendants().Count(x => x.Name.LocalName == "tspan");
                    return (Top: top, Lines: lines);
                })
                .OrderBy(x => x.Top)
                .ToList();
            Assert.AreEqual(2, texts.Count, $"[{context}] Expected two legend entries.");
            Assert.IsTrue(texts.Max(x => x.Lines) > 1, $"[{context}] Expected the long series name to wrap.");
            // Excel gives all entries the same row height, the height of the highest entry (16.3px per line at 10pt), plus 7.85px between them.
            var gap = texts[1].Top - texts[0].Top;
            var maxLines = texts.Max(x => x.Lines);
            Assert.AreEqual(maxLines * 16.28 + 7.87, gap, 1.0,
                $"[{context}] The lower legend entry starts {gap:0.0}px below the upper one. The longest entry has {maxLines} lines.");
        }

        private static double GetTranslateY(XElement e)
        {
            var transform = (string?)e.Attribute("transform") ?? "";
            var m = System.Text.RegularExpressions.Regex.Match(transform, @"translate\(\s*(-?[\d.]+)[\s,]+(-?[\d.]+)\s*\)");
            Assert.IsTrue(m.Success, $"No translate in '{transform}'.");
            return double.Parse(m.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// The plot area and the right legend placed as in Excel. The expected values are Excel's, in pixels, from the LongNames sheet
        /// of LegendGap_EPPlus.xlsx (EPPlus default style, Calibri 10pt axis and legend text, 260px high).
        /// On a bar chart the plot area ends 21.5px before the keys plus half the last value label ("50", 6.8px); a column chart has no such label.
        /// The key is 7.27px, the text ends 13.33px from the chart edge, and the legend is centered on the chart height.
        /// </summary>
        [TestMethod]
        [DataRow(eBarChartType.BarClustered, 600, "Series 1", 505.9, 533.8)]
        [DataRow(eBarChartType.BarClustered, 600, LongName, 398.0, 426.2)]
        [DataRow(eBarChartType.BarClustered, 800, LongName, 598.1, 626.0)]
        [DataRow(eBarChartType.ColumnClustered, 600, LongName, 404.7, 426.2)]
        public void RightLegend_PlotAreaAndLegendAreWhereExcelPutsThem(eBarChartType type, int width, string name, double plotRight, double keyLeft)
        {
            var context = $"{type}/{width}/{name}";
            var doc = RenderChart(type, width, name, true, true, context);
            var plot = GetPlotArea(doc, context);
            var keys = GetLegendKeys(doc, context);

            Assert.AreEqual(14.67, plot.Top, Tolerance, $"[{context}] Plot area top.");
            Assert.AreEqual(plotRight, plot.Right, Tolerance, $"[{context}] Plot area right.");
            Assert.AreEqual(2, keys.Count, $"[{context}] Legend keys.");
            foreach (var k in keys)
            {
                Assert.AreEqual(keyLeft, k.Left, Tolerance, $"[{context}] Legend key left.");
                Assert.AreEqual(7.27, k.Size, 0.1, $"[{context}] Legend key size.");
            }
            Assert.AreEqual(24.2, Math.Abs(keys[1].CenterY - keys[0].CenterY), Tolerance, $"[{context}] Distance between the legend keys.");
            Assert.AreEqual(129.7, keys.Average(k => k.CenterY), Tolerance, $"[{context}] The legend is centered on the chart height (130px).");
            Assert.AreEqual(width - 13.33, GetLegendTextRight(doc, context), Tolerance, $"[{context}] End of the legend text.");
        }

        /// <summary>
        /// Without a legend the plot area ends 11pt (14.67px) from the chart edge plus half the last value label ("50" in Calibri 10pt, 6.76px).
        /// Calibrated with SvgRenderer-AxisUnitCalibration.xlsx (64 charts) and the LegendGap workbooks.
        /// </summary>
        [TestMethod]
        [DataRow(eBarChartType.BarClustered, 400)]
        [DataRow(eBarChartType.BarClustered, 600)]
        public void NoLegend_PlotAreaEndsAtTheMarginPlusHalfTheLastLabel(eBarChartType type, int width)
        {
            var context = $"{type}/{width}/NoLegend";
            var doc = RenderChart(type, width, "Series 1", false, true, context);
            var plot = GetPlotArea(doc, context);
            Assert.AreEqual(14.67, plot.Top, Tolerance, $"[{context}] Plot area top.");
            Assert.AreEqual(width - 14.67 - 6.76, plot.Right, Tolerance, $"[{context}] Plot area right.");
        }

        /// <summary>
        /// Excel's coordinates are read from its svg export, at 1/3.4375 pixel, and its text measuring differs slightly from EPPlus.
        /// </summary>
        const double Tolerance = 1.0;

        static readonly Regex _translate = new Regex(@"translate\(\s*(-?[\d.]+)[\s,]+(-?[\d.]+)\s*\)");

        private static (double X, double Y) GetTranslate(XElement e)
        {
            var m = _translate.Match((string?)e.Attribute("transform") ?? "");
            return m.Success ? (Parse(m.Groups[1].Value), Parse(m.Groups[2].Value)) : (0D, 0D);
        }

        private static double Parse(string? s)
        {
            return double.Parse((s ?? "0").Replace("px", ""), CultureInfo.InvariantCulture);
        }

        private static XElement GetGroup(XDocument doc, string dataName, string context)
        {
            var g = doc.Descendants().FirstOrDefault(x => x.Name.LocalName == "g" && (string?)x.Attribute("data-name") == dataName);
            Assert.IsNotNull(g, $"[{context}] The svg has no {dataName} group.");
            return g!;
        }

        private static (double Top, double Right) GetPlotArea(XDocument doc, string context)
        {
            var group = GetGroup(doc, "PlotArea", context);
            var rect = group.Elements().First(x => x.Name.LocalName == "rect" && (string?)x.Attribute("data-name") == "PlotArea_Rectangle");
            var (x, y) = GetTranslate(group);
            return (y, x + Parse((string?)rect.Attribute("width")));
        }

        /// <summary>
        /// The position of an element in chart coordinates: the sum of the translates of the groups it is in.
        /// </summary>
        private static (double X, double Y) GetOffset(XElement e)
        {
            double x = 0, y = 0;
            foreach (var g in e.Ancestors().Where(a => a.Name.LocalName == "g"))
            {
                var t = GetTranslate(g);
                x += t.X;
                y += t.Y;
            }
            return (x, y);
        }

        private static List<(double Left, double CenterY, double Size)> GetLegendKeys(XDocument doc, string context)
        {
            var legend = GetGroup(doc, "Legend", context);
            //The keys are the rectangles of the legend outside the text bodies, except the legend background, which is the first rectangle.
            var background = legend.Elements().First(r => r.Name.LocalName == "rect");
            return legend.Descendants()
                .Where(x => x.Name.LocalName == "rect" && x != background && x.Ancestors().All(a => (string?)a.Attribute("data-name") != "Textbody"))
                .Select(r =>
                {
                    var (ox, oy) = GetOffset(r);
                    var size = Parse((string?)r.Attribute("width"));
                    return (Left: ox + Parse((string?)r.Attribute("x")), CenterY: oy + Parse((string?)r.Attribute("y")) + Parse((string?)r.Attribute("height")) / 2, Size: size);
                })
                .ToList();
        }

        private static double GetLegendTextRight(XDocument doc, string context)
        {
            var legend = GetGroup(doc, "Legend", context);
            return legend.Descendants().Where(x => x.Name.LocalName == "tspan")
                .Select(t => GetOffset(t).X + Parse((string?)t.Attribute("x")) + Parse((string?)t.Attribute("textLength")))
                .Max();
        }

        private static XElement RenderLegend(eBarChartType type, int width, string name, string context)
        {
            var doc = RenderChart(type, width, name, true, false, context);
            return GetGroup(doc, "Legend", context);
        }

        /// <summary>
        /// Renders a chart with the data of the LegendGap workbooks. With <paramref name="calibri"/> the axis and legend text is Calibri 10pt,
        /// measured with the system fonts, as in the LongNames sheet. The test is Inconclusive when Calibri is not installed.
        /// </summary>
        private static XDocument RenderChart(eBarChartType type, int width, string name, bool legend, bool calibri, string context)
        {
            using (var p = calibri ? CreateSystemFontsPackage() : CreatePackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1"].Value = "Category";
                ws.Cells["B1"].Value = name;
                ws.Cells["C1"].Value = "Series 2";
                var cats = new[] { "A", "B", "C", "D" };
                var s1 = new[] { 12d, 31d, 27d, 45d };
                var s2 = new[] { 30d, 25d, 40d, 35d };
                for (int r = 0; r < cats.Length; r++)
                {
                    ws.Cells[r + 2, 1].Value = cats[r];
                    ws.Cells[r + 2, 2].Value = s1[r];
                    ws.Cells[r + 2, 3].Value = s2[r];
                }

                var chart = ws.Drawings.AddBarChart("Chart", type);
                chart.Series.Add(ws.Cells["B2:B5"], ws.Cells["A2:A5"]).Header = name;
                chart.Series.Add(ws.Cells["C2:C5"], ws.Cells["A2:A5"]).Header = "Series 2";
                chart.Legend.Position = eLegendPosition.Right;
                chart.Legend.Font.SetFromFont("Calibri", 10);
                if (calibri)
                {
                    chart.XAxis.Font.SetFromFont("Calibri", 10);
                    chart.YAxis.Font.SetFromFont("Calibri", 10);
                }
                if (legend == false)
                {
                    chart.Legend.Remove();
                }
                chart.SetSize(width, 260);

                return AssertValidSvg(chart.ToSvg(DeterministicOptions), context);
            }
        }

        private static ExcelPackage CreateSystemFontsPackage()
        {
            var engine = new OpenTypeFontEngine(cfg =>
            {
                cfg.FontDirectories.Add(FontFolder);
                cfg.SearchSystemDirectories = true;
            });
            RequireFont(engine, "Calibri");
            var p = new ExcelPackage();
            p.Workbook.UseFontEngine(engine);
            return p;
        }
    }
}
