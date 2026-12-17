using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;
using System.Globalization;
using System.Text.RegularExpressions;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTestViewModel
{
    /// <summary>
    /// Axis bugs left after the loop limits were added (see <see cref="AxisUnitLoopTests"/>). Unlike those, these charts render,
    /// but the result is wrong, too slow, or an exception. Each test fails until its bug is fixed.
    /// </summary>
    [TestClass]
    public class AxisRenderingBugTests
    {
        [TestInitialize]
        public void SetLicense() => ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");

        static ExcelChart CreateLineChart(ExcelPackage package, int points, Func<int, object> category, Func<int, double> value, string? categoryFormat = null)
        {
            var ws = package.Workbook.Worksheets.Add("Data");
            for (var row = 1; row <= points; row++)
            {
                ws.Cells[row, 1].Value = category(row);
                if (categoryFormat != null) ws.Cells[row, 1].Style.Numberformat.Format = categoryFormat;
                ws.Cells[row, 2].Value = value(row);
            }
            var chart = ws.Drawings.AddLineChart("Chart", eLineChartType.Line);
            chart.Series.Add($"B1:B{points}", $"A1:A{points}");
            chart.SetPosition(0, 0, 3, 0);
            chart.SetSize(800, 400);
            return chart;
        }

        static ExcelChart CreateColumnChart(ExcelPackage package, int points)
        {
            var ws = package.Workbook.Worksheets.Add("Data");
            for (var row = 1; row <= points; row++)
            {
                ws.Cells[row, 1].Value = $"Item {row}";
                ws.Cells[row, 2].Value = row * 50;
            }
            var chart = ws.Drawings.AddBarChart("Chart", eBarChartType.ColumnClustered);
            chart.Series.Add($"B1:B{points}", $"A1:A{points}");
            chart.SetPosition(0, 0, 3, 0);
            chart.SetSize(600, 400);
            return chart;
        }

        //Regex.Matches returns a MatchCollection, which is only a non-generic IEnumerable on .NET Framework, so the queries start with Cast<Match>().

        /// <summary>The texts of the svg that are numbers, as the value axis labels are. Category labels are "Item n".</summary>
        static List<string> NumberLabels(string svg) =>
            Regex.Matches(svg, "<text[^>]*>(?:<tspan[^>]*>)?([^<]+)")
                 .Cast<Match>()
                 .Select(m => m.Groups[1].Value.Trim())
                 .Where(t => double.TryParse(t, NumberStyles.Float, CultureInfo.CurrentCulture, out _))
                 .ToList();

        /// <summary>The value of one coordinate (x or y) of each use of a gridline definition, e.g. xMinorGridLine.</summary>
        static List<double> GridlineCoordinates(string svg, string gridlineId, string attribute) =>
            Regex.Matches(svg, "<use[^>]*" + gridlineId + "[^>]*>")
                 .Cast<Match>()
                 .Select(m => Regex.Match(m.Value, "\\b" + attribute + "=\"([-0-9.]+)\""))
                 .Where(m => m.Success)
                 .Select(m => double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture))
                 .ToList();

        /// <summary>
        /// A log axis from 0.001 to 1 has the labels 0.001, 0.01, 0.1 and 1. Only the first is drawn, as the label loop in
        /// ChartAxisRenderer.GetAxisValue stops at l.Count &lt; Max: the axis max (1), where MaxAxisSteps was meant.
        /// </summary>
        [TestMethod]
        public void ToSvg_LogAxisEndingAtOne_HasALabelPerPowerOfTheBase()
        {
            using var package = new ExcelPackage();
            var chart = CreateLineChart(package, 5, r => $"Item {r}", r => r * 0.1);
            chart.YAxis.LogBase = 10;
            chart.YAxis.MinValue = 0.001;
            chart.YAxis.MaxValue = 1;

            var labels = NumberLabels(chart.ToSvg());

            Assert.AreEqual(4, labels.Count, $"Value axis labels: {string.Join(" ", labels)}");
        }

        /// <summary>
        /// A value axis from 0 to 300 with a major unit of 1 gets the automatic minor unit 0.2: 1500 minor gridlines.
        /// The gridline loop stops after MaxAxisSteps (1000), so the minor gridlines end about three quarters up the plot area.
        /// The automatic minor unit is not checked like a set one (GetUsableMinorUnit), so it reaches the loop and is cut off there.
        /// Minor gridlines must cover the same part of the axis as the major gridlines.
        /// </summary>
        [TestMethod]
        public void ToSvg_ValueAxisWithManyAutomaticMinorUnits_MinorGridlinesCoverTheWholeAxis()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package, 5);
            chart.YAxis.MajorUnit = 1;
            chart.YAxis.AddGridlines(true, true);

            var svg = chart.ToSvg();
            var major = GridlineCoordinates(svg, "xMajorGridLine", "y");
            var minor = GridlineCoordinates(svg, "xMinorGridLine", "y");

            Assert.IsTrue(major.Count > 0, "No major gridlines.");
            Assert.IsTrue(minor.Count > 0, "No minor gridlines.");
            Assert.AreEqual(major.Min(), minor.Min(), 1, $"The minor gridlines start at y {minor.Min()}, the major ones at {major.Min()}.");
            Assert.AreEqual(major.Max(), minor.Max(), 1, $"The minor gridlines end at y {minor.Max()}, the major ones at {major.Max()}.");
        }

        /// <summary>
        /// Five years of daily data takes about 13 seconds to render. ChartAxisRenderer.GetBaseUnit reads all axis values from
        /// the worksheet on every call, and it is called once per label (AddTextboxes, GetAxisItemLeft, GetDateSlotPosition),
        /// so the time grows with the square of the number of points.
        /// </summary>
        [TestMethod]
        [Timeout(5000, CooperativeCancellation = false)]
        public void ToSvg_DateAxisWithFiveYearsOfDailyData_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var start = new DateTime(2020, 1, 1);
            var chart = CreateLineChart(package, 1826, r => start.AddDays(r - 1), r => r % 100, "yyyy-mm-dd");

            var svg = chart.ToSvg();

            Assert.IsFalse(string.IsNullOrEmpty(svg));
        }

        /// <summary>
        /// The same chart with a major unit of one day takes more than 40 seconds: one label per day, each calling GetBaseUnit.
        /// </summary>
        [TestMethod]
        [Timeout(5000, CooperativeCancellation = false)]
        public void ToSvg_DateAxisWithFiveYearsOfDailyDataAndMajorUnitOfOneDay_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var start = new DateTime(2020, 1, 1);
            var chart = CreateLineChart(package, 1826, r => start.AddDays(r - 1), r => r % 100, "yyyy-mm-dd");
            chart.XAxis.MajorUnit = 1;
            chart.XAxis.MajorTimeUnit = eTimeUnit.Days;

            var svg = chart.ToSvg();

            Assert.IsFalse(string.IsNullOrEmpty(svg));
        }

        /// <summary>
        /// A date axis that ends in the year 9999 throws "The added or subtracted value results in an un-representable DateTime".
        /// DateAxisScaleCalculator.FitAsVerticalDiagonalText steps with date.AddDays(1).AddYears(interval) past DateTime.MaxValue.
        /// </summary>
        [TestMethod]
        public void ToSvg_DateAxisEndingInYear9999_DoesNotThrow()
        {
            using var package = new ExcelPackage();
            var chart = CreateLineChart(package, 2, r => r == 1 ? new DateTime(1900, 1, 1) : new DateTime(9999, 12, 31), r => r, "yyyy-mm-dd");

            var svg = chart.ToSvg();

            Assert.IsFalse(string.IsNullOrEmpty(svg));
        }

        /// <summary>
        /// On a category axis MinorUnit is stored as c:tickMarkSkip, a whole number of categories. GetUsableTickMarkSkip rounds a
        /// fractional skip for the major unit, but 2.5 renders differently from both 2 and 3, so the unrounded value still reaches
        /// the renderer, likely through GetUsableMinorUnit, which reads the same node. A fractional skip should render as a whole one.
        /// </summary>
        [TestMethod]
        public void ToSvg_TextCategoryAxisWithFractionalTickMarkSkip_RendersAsAWholeSkip()
        {
            static int LineCount(double skip)
            {
                using var package = new ExcelPackage();
                var chart = CreateLineChart(package, 12, r => $"Item {r}", r => r);
                chart.XAxis.MinorUnit = skip;
                return Regex.Matches(chart.ToSvg(), "<line").Count;
            }

            var two = LineCount(2);
            var three = LineCount(3);
            var twoAndAHalf = LineCount(2.5);

            Assert.IsTrue(twoAndAHalf == two || twoAndAHalf == three,
                $"A skip of 2.5 gives {twoAndAHalf} lines, 2 gives {two} and 3 gives {three}.");
        }
    }
}
