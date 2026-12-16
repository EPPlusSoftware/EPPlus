using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using System.Drawing;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTextContainer
{
    /// <summary>
    /// Compares the SVG of a set of charts with baseline files, saved before step 2 of the TextContainer refactor
    /// (live layout, the text box rotation point as a parent Transform). Baselines that changed in step 2 were checked
    /// to place every element at the same position and then replaced.
    /// The charts cover every place that sets a rotation point: text boxes (titles, axis titles, rotated
    /// axis labels, rotated data labels, trendline labels), rotated and exploded pie charts, and the
    /// counter-rotated data labels inside them. (Doughnut charts cannot be rendered to SVG.)
    ///
    /// A missing baseline file is written from the current output and the test is reported as inconclusive,
    /// so delete a baseline file to accept a new output on purpose.
    /// Numbers are compared with a small tolerance so floating point noise from the changed matrix order
    /// does not fail the test; everything else must match exactly.
    /// The charts use the default chart fonts of this machine, so the baselines are only valid on a machine
    /// with the same fonts installed.
    /// </summary>
    [TestClass]
    public class SvgBaselineComparisonTests : TestBase
    {
        const double NumberTolerance = 0.01;
        const string BaselineFolderName = "SvgBaseline";

        #region Scenarios
        [TestMethod]
        [DataRow("ColumnTitles")]
        [DataRow("ColumnRotatedTitle")]
        [DataRow("ColumnAxisLabelsMinus45")]
        [DataRow("ColumnAxisLabels90")]
        [DataRow("ColumnAxisLabelsFilled")]
        [DataRow("ColumnDataLabels")]
        [DataRow("ColumnDataLabelsRotatedFilled")]
        [DataRow("ColumnDataLabelsRotated90")]
        [DataRow("BarDataLabelsRotated")]
        [DataRow("LineTrendline")]
        [DataRow("PieLabels")]
        [DataRow("PieRotatedLabels")]
        [DataRow("PieRotatedLabelsRotatedText")]
        [DataRow("PieRotatedExploded")]
        public void Svg_MatchesBaseline(string scenario)
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                FillData(ws);
                var chart = CreateChart(ws, scenario);

                var svg = chart.ToSvg();

                CompareWithBaseline(scenario, svg);
            }
        }

        internal static void FillData(ExcelWorksheet ws)
        {
            ws.Cells["A1"].Value = "Category";
            ws.Cells["B1"].Value = "Value";
            var categories = new[] { "North region", "South region", "East region", "West region", "Central region" };
            var values = new[] { 3d, 5d, 7d, 9d, 4d };
            for (int i = 0; i < categories.Length; i++)
            {
                ws.Cells[i + 2, 1].Value = categories[i];
                ws.Cells[i + 2, 2].Value = values[i];
            }
        }

        internal static ExcelChart CreateChart(ExcelWorksheet ws, string scenario)
        {
            switch (scenario)
            {
                case "ColumnTitles":
                    {
                        var chart = AddColumn(ws);
                        chart.Title.Text = "Sales by region";
                        chart.XAxis.Title.Text = "Category axis";
                        chart.YAxis.Title.Text = "Value axis";
                        chart.YAxis.Title.TextBody.Rotation = -90;
                        return chart;
                    }
                case "ColumnRotatedTitle":
                    {
                        var chart = AddColumn(ws);
                        chart.Title.Text = "Rotated title";
                        chart.Title.TextBody.Rotation = -30;
                        chart.Title.Fill.Style = eFillStyle.SolidFill;
                        chart.Title.Fill.Color = Color.FromArgb(255, 255, 0);
                        return chart;
                    }
                case "ColumnAxisLabelsMinus45":
                    {
                        var chart = AddColumn(ws);
                        chart.XAxis.TextBody.Rotation = -45;
                        return chart;
                    }
                case "ColumnAxisLabels90":
                    {
                        var chart = AddColumn(ws);
                        chart.XAxis.TextBody.Rotation = 90;
                        chart.YAxis.TextBody.Rotation = -90;
                        return chart;
                    }
                case "ColumnAxisLabelsFilled":
                    {
                        var chart = AddColumn(ws);
                        chart.XAxis.TextBody.Rotation = -45;
                        chart.XAxis.Fill.Style = eFillStyle.SolidFill;
                        chart.XAxis.Fill.Color = Color.FromArgb(200, 230, 255);
                        return chart;
                    }
                case "ColumnDataLabels":
                    {
                        var chart = AddColumn(ws);
                        chart.Series[0].DataLabel.ShowValue = true;
                        return chart;
                    }
                case "ColumnDataLabelsRotatedFilled":
                    {
                        var chart = AddColumn(ws);
                        chart.Series[0].DataLabel.ShowValue = true;
                        chart.Series[0].DataLabel.TextBody.Rotation = -45;
                        chart.Series[0].DataLabel.Fill.Style = eFillStyle.SolidFill;
                        chart.Series[0].DataLabel.Fill.Color = Color.FromArgb(255, 255, 0);
                        return chart;
                    }
                case "ColumnDataLabelsRotated90":
                    {
                        var chart = AddColumn(ws);
                        chart.Series[0].DataLabel.ShowValue = true;
                        chart.Series[0].DataLabel.ShowCategory = true;
                        chart.Series[0].DataLabel.TextBody.Rotation = -90;
                        return chart;
                    }
                case "BarDataLabelsRotated":
                    {
                        var chart = ws.Drawings.AddBarChart("Chart1", eBarChartType.BarClustered);
                        Setup(chart);
                        chart.Series[0].DataLabel.ShowValue = true;
                        chart.Series[0].DataLabel.TextBody.Rotation = -45;
                        chart.YAxis.TextBody.Rotation = 30;
                        return chart;
                    }
                case "LineTrendline":
                    {
                        var chart = ws.Drawings.AddLineChart("Chart1", eLineChartType.Line);
                        Setup(chart);
                        var trendline = chart.Series[0].TrendLines.Add(eTrendLine.Linear);
                        trendline.DisplayEquation = true;
                        trendline.DisplayRSquaredValue = true;
                        return chart;
                    }
                case "PieLabels":
                    {
                        var chart = ws.Drawings.AddPieChart("Chart1", ePieChartType.Pie);
                        Setup(chart);
                        chart.Series[0].DataLabel.ShowPercent = true;
                        chart.Series[0].DataLabel.ShowCategory = true;
                        return chart;
                    }
                case "PieRotatedLabels":
                    {
                        var chart = ws.Drawings.AddPieChart("Chart1", ePieChartType.Pie);
                        Setup(chart);
                        chart.FirstSliceAngle = 60;
                        chart.Series[0].DataLabel.ShowValue = true;
                        chart.Series[0].DataLabel.ShowCategory = true;
                        return chart;
                    }
                case "PieRotatedLabelsRotatedText":
                    {
                        var chart = ws.Drawings.AddPieChart("Chart1", ePieChartType.Pie);
                        Setup(chart);
                        chart.FirstSliceAngle = 60;
                        chart.Series[0].DataLabel.ShowValue = true;
                        chart.Series[0].DataLabel.TextBody.Rotation = -30;
                        return chart;
                    }
                case "PieRotatedExploded":
                    {
                        var chart = ws.Drawings.AddPieChart("Chart1", ePieChartType.Pie);
                        Setup(chart);
                        chart.FirstSliceAngle = 120;
                        chart.Series[0].Explosion = 15;
                        chart.Series[0].DataLabel.ShowValue = true;
                        chart.Series[0].DataLabel.ShowCategory = true;
                        return chart;
                    }
                default:
                    throw new ArgumentException("Unknown scenario " + scenario, nameof(scenario));
            }
        }

        private static ExcelBarChart AddColumn(ExcelWorksheet ws)
        {
            var chart = ws.Drawings.AddBarChart("Chart1", eBarChartType.ColumnClustered);
            Setup(chart);
            return chart;
        }

        private static void Setup(ExcelChart chart)
        {
            chart.SetPosition(1, 0, 4, 0);
            chart.SetSize(600, 400);
            chart.Series.Add("Sheet1!B2:B6", "Sheet1!A2:A6");
            chart.Legend.Remove();
        }
        #endregion

        #region Comparison
        private static string GetBaselineFolder([CallerFilePath] string sourceFile = "")
        {
            return Path.Combine(Path.GetDirectoryName(sourceFile), BaselineFolderName);
        }

        private static void CompareWithBaseline(string scenario, string actual)
        {
            var folder = GetBaselineFolder();
            var baselineFile = Path.Combine(folder, scenario + ".svg");
            if (File.Exists(baselineFile) == false)
            {
                Directory.CreateDirectory(folder);
                File.WriteAllText(baselineFile, actual);
                Assert.Inconclusive($"No baseline existed. It was written from the current output: {baselineFile}");
            }

            var expected = File.ReadAllText(baselineFile);
            var difference = FindDifference(NormalizeIdPrefix(expected), NormalizeIdPrefix(actual), NumberTolerance);
            if (difference != null)
            {
                var actualFolder = Path.Combine(Path.GetTempPath(), "EPPlusSvgBaselineActual");
                Directory.CreateDirectory(actualFolder);
                var actualFile = Path.Combine(actualFolder, scenario + ".svg");
                File.WriteAllText(actualFile, actual);
                Assert.Fail($"The SVG for '{scenario}' differs from the baseline. {difference}{Environment.NewLine}" +
                            $"Baseline: {baselineFile}{Environment.NewLine}Actual: {actualFile}");
            }
        }

        static readonly Regex IdPrefix = new Regex(@"id=""(e[0-9a-f]{8})_", RegexOptions.Compiled);

        /// <summary>
        /// Every render starts its element ids with a random prefix ("e" and 8 hex digits). Replace it with a fixed text.
        /// </summary>
        internal static string NormalizeIdPrefix(string svg)
        {
            var match = IdPrefix.Match(svg);
            if (match.Success == false)
            {
                return svg;
            }
            return svg.Replace(match.Groups[1].Value, "IDPREFIX");
        }

        static readonly Regex NumberOrText =new Regex(@"-?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?|[^-\d]+|-", RegexOptions.Compiled);

        /// <summary>
        /// Compares two SVG strings token by token. Numbers may differ by <paramref name="tolerance"/>, other text must match.
        /// </summary>
        /// <returns>A description of the first difference, or null if they match.</returns>
        internal static string FindDifference(string expected, string actual, double tolerance)
        {
            var e = NumberOrText.Matches(expected);
            var a = NumberOrText.Matches(actual);
            var count = Math.Min(e.Count, a.Count);
            for (int i = 0; i < count; i++)
            {
                var et = e[i].Value;
                var at = a[i].Value;
                if (et == at) continue;

                if (IsNumber(et, out var en) && IsNumber(at, out var an))
                {
                    if (Math.Abs(en - an) <= tolerance) continue;
                    return $"Number {et} became {at} at position {e[i].Index}. Context: ...{Context(expected, e[i].Index)}...";
                }
                return $"Text '{Shorten(et)}' became '{Shorten(at)}' at position {e[i].Index}. Context: ...{Context(expected, e[i].Index)}...";
            }
            if (e.Count != a.Count)
            {
                return $"The baseline has {e.Count} tokens and the output {a.Count}. The first {count} match.";
            }
            return null;
        }

        private static bool IsNumber(string s, out double value)
        {
            return double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out value);
        }

        private static string Context(string s, int index)
        {
            var start = Math.Max(0, index - 150);
            var length = Math.Min(s.Length - start, 300);
            return s.Substring(start, length);
        }

        private static string Shorten(string s)
        {
            return s.Length > 80 ? s.Substring(0, 80) + "..." : s;
        }
        #endregion

        #region Tests of the comparison itself
        [TestMethod]
        public void FindDifference_AllowsSmallNumberDifferences()
        {
            Assert.IsNull(FindDifference("<g transform=\"translate(10.5, -3)\">", "<g transform=\"translate(10.504, -3.002)\">", NumberTolerance));
        }

        [TestMethod]
        public void FindDifference_ReportsLargeNumberDifferences()
        {
            Assert.IsNotNull(FindDifference("<rect x=\"10.5\"/>", "<rect x=\"11.5\"/>", NumberTolerance));
        }

        [TestMethod]
        public void NormalizeIdPrefix_MakesRandomIdsEqual()
        {
            var a = "<clipPath id=\"ea4772569_PlotArea_clip\"/><g clip-path=\"url(#ea4772569_PlotArea_clip)\"/>";
            var b = "<clipPath id=\"e0c03da2d_PlotArea_clip\"/><g clip-path=\"url(#e0c03da2d_PlotArea_clip)\"/>";
            Assert.AreEqual(NormalizeIdPrefix(a), NormalizeIdPrefix(b));
        }

        [TestMethod]
        public void FindDifference_ReportsTextAndLengthDifferences()
        {
            Assert.IsNotNull(FindDifference("<rect x=\"1\"/>", "<circle x=\"1\"/>", NumberTolerance));
            Assert.IsNotNull(FindDifference("<rect x=\"1\"/>", "<rect x=\"1\"/><rect/>", NumberTolerance));
        }
        #endregion
    }
}
