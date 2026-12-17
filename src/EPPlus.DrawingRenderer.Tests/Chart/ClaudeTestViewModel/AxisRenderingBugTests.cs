using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;
using System.Globalization;
using System.Text.RegularExpressions;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTestViewModel
{
    /// <summary>
    /// Axis bugs left after the loop limits were added (see <see cref="AxisUnitLoopTests"/>). Unlike those, these charts render,
    /// but the result is wrong or too slow. Each test fails until its bug is fixed.
    /// <para>
    /// Out of scope, so not tested: dates Excel can not show (before 1900-03-01, its 1900 leap year bug), dates 100 or more years
    /// from now, and axes with more than 100 labels, as few charts have room for them. That rules out a date axis ending in 9999,
    /// a date axis with one label per day over years, and minor gridlines cut short on a value axis with hundreds of major units.
    /// </para>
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

        //Regex.Matches returns a MatchCollection, which is only a non-generic IEnumerable on .NET Framework, so the queries start with Cast<Match>().

        /// <summary>The texts of the svg that are numbers, as the value axis labels are. Category labels are "Item n".</summary>
        static List<string> NumberLabels(string svg) =>
            Regex.Matches(svg, "<text[^>]*>(?:<tspan[^>]*>)?([^<]+)")
                 .Cast<Match>()
                 .Select(m => m.Groups[1].Value.Trim())
                 .Where(t => double.TryParse(t, NumberStyles.Float, CultureInfo.CurrentCulture, out _))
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
        /// Five years of daily data takes about 13 seconds to render, although the axis only has a few dozen labels.
        /// ChartAxisRenderer.GetBaseUnit reads all axis values from the worksheet on every call, and it is called for every
        /// position on the date axis (data points, labels, tick marks), so the time grows with the square of the number of points.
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
