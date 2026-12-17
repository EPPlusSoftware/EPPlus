using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTestViewModel
{
    /// <summary>
    /// Axis settings that make ToSvg run for what seems like forever. The axis renderer uses the units and limits set on the
    /// axis as they are, and builds the axis values, tick marks and gridlines with loops that only end when the value passes
    /// the axis max. A unit that is too small, negative or truncated to zero, or a log axis that starts at or below zero,
    /// makes those loops (nearly) endless. See also <see cref="AxisMajorUnitTests"/>.
    /// <para>
    /// Each test fails by timing out until the renderer falls back to an automatic unit or caps the loops.
    /// The timeout can not stop the render, so the test host keeps a busy thread per failing test until it exits.
    /// </para>
    /// </summary>
    [TestClass]
    public class AxisUnitLoopTests
    {
        const int TimeoutMs = 5000;

        [TestInitialize]
        public void SetLicense() => ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");

        /// <summary>A column chart with five points from 50 to 250, so the value axis goes from 0 to 300.</summary>
        static ExcelChart CreateColumnChart(ExcelPackage package, bool dateCategories = false)
        {
            var ws = package.Workbook.Worksheets.Add("Data");
            for (var row = 1; row <= 5; row++)
            {
                if (dateCategories)
                {
                    ws.Cells[row, 1].Value = new DateTime(2024, 1, row);
                    ws.Cells[row, 1].Style.Numberformat.Format = "yyyy-mm-dd";
                }
                else
                {
                    ws.Cells[row, 1].Value = $"Item {row}";
                }
                ws.Cells[row, 2].Value = row * 50;
            }
            var chart = ws.Drawings.AddBarChart("Chart", eBarChartType.ColumnClustered);
            chart.Series.Add("B1:B5", "A1:A5");
            chart.SetPosition(0, 0, 3, 0);
            chart.SetSize(600, 400);
            return chart;
        }

        static void AssertRenders(ExcelChart chart)
        {
            var svg = chart.ToSvg();
            Assert.IsFalse(string.IsNullOrEmpty(svg));
        }

        /// <summary>
        /// 0.01 is a plausible value, not an absurd one, but gives 30 001 axis values. They are all created, measured and then
        /// thinned out by ShrinkList one RemoveAt at a time, which takes far longer than the timeout.
        /// ChartAxisRenderer.GetAxisValue, the linear loop.
        /// </summary>
        [TestMethod]
        [Timeout(TimeoutMs, CooperativeCancellation = false)]
        public void ToSvg_ValueAxisWithMajorUnitGivingThirtyThousandTicks_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package);
            chart.YAxis.MajorUnit = 0.01;

            AssertRenders(chart);
        }

        /// <summary>
        /// The minor unit is read from the axis without a check, and the minor gridlines are made one per unit: 3 000 000 000 of them.
        /// ChartAxisRenderer: MinorUnit = Axis.MinorUnit ?? ..., then GetGridLinePositionsLinear.
        /// </summary>
        [TestMethod]
        [Timeout(TimeoutMs, CooperativeCancellation = false)]
        public void ToSvg_ValueAxisWithTinyMinorUnitAndMinorGridlines_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package);
            chart.YAxis.MinorUnit = 0.0000001;
            chart.YAxis.AddGridlines(false, true);

            AssertRenders(chart);
        }

        /// <summary>The same tiny minor unit, drawn as minor tick marks instead. ChartAxisRenderer.AddTickmarksLinear.</summary>
        [TestMethod]
        [Timeout(TimeoutMs, CooperativeCancellation = false)]
        public void ToSvg_ValueAxisWithTinyMinorUnitAndMinorTickMarks_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package);
            chart.YAxis.MinorUnit = 0.0000001;
            chart.YAxis.MinorTickMark = eAxisTickMark.Out;

            AssertRenders(chart);
        }

        /// <summary>
        /// A negative minor unit makes the gridline loop count down from the axis min, so it never passes the max.
        /// A minor unit of 0 is caught by the loop's units == 0 check, a negative one is not. GetGridLinePositionsLinear.
        /// </summary>
        [TestMethod]
        [Timeout(TimeoutMs, CooperativeCancellation = false)]
        public void ToSvg_ValueAxisWithNegativeMinorUnitAndMinorGridlines_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package);
            chart.YAxis.MinorUnit = -1;
            chart.YAxis.AddGridlines(false, true);

            AssertRenders(chart);
        }

        /// <summary>
        /// A log axis is built by multiplying from the min. From 0 the value stays 0, so it never passes the max.
        /// ChartAxisRenderer.GetAxisValue (the log loop), AddTickmarksLogarithmic and GetGridLinePositionsLogarithmic;
        /// ValueAxisScaleCalculator.GetLogScale uses the locked min as it is.
        /// </summary>
        [TestMethod]
        [Timeout(TimeoutMs, CooperativeCancellation = false)]
        public void ToSvg_LogAxisWithMinValueZero_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package);
            chart.YAxis.LogBase = 10;
            chart.YAxis.MinValue = 0;

            AssertRenders(chart);
        }

        /// <summary>From a negative min, multiplying by the base moves further away from the max. Same loops as the zero min.</summary>
        [TestMethod]
        [Timeout(TimeoutMs, CooperativeCancellation = false)]
        public void ToSvg_LogAxisWithNegativeMinValue_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package);
            chart.YAxis.LogBase = 10;
            chart.YAxis.MinValue = -1;

            AssertRenders(chart);
        }

        /// <summary>
        /// A date axis steps with whole units: AddDays((int)0.5) is AddDays(0), so the date never moves. The loops check
        /// units == 0 on the double, not on the truncated step. DateAxisScaleCalculator reads the locked interval as (int),
        /// ChartAxisRenderer.GetAxisValue (the date loop) and AddTickmarksLinear (the date branch).
        /// </summary>
        [TestMethod]
        [Timeout(TimeoutMs, CooperativeCancellation = false)]
        public void ToSvg_DateAxisWithMajorUnitBelowOneDay_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package, dateCategories: true);
            chart.XAxis.MajorUnit = 0.5;

            AssertRenders(chart);
        }

        /// <summary>The same with months as the time unit: AddMonths((int)0.5) is AddMonths(0).</summary>
        [TestMethod]
        [Timeout(TimeoutMs, CooperativeCancellation = false)]
        public void ToSvg_DateAxisWithMajorUnitBelowOneMonth_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package, dateCategories: true);
            chart.XAxis.MajorUnit = 0.5;
            chart.XAxis.MajorTimeUnit = eTimeUnit.Months;

            AssertRenders(chart);
        }

        /// <summary>
        /// The date axis takes the minor unit from the axis as it is, so a negative one makes the minor gridlines count down
        /// from the axis min. ChartAxisRenderer: MinorUnit = Axis.MinorUnit ?? 1, then GetGridLinePositionsLinear.
        /// </summary>
        [TestMethod]
        [Timeout(TimeoutMs, CooperativeCancellation = false)]
        public void ToSvg_DateAxisWithNegativeMinorUnitAndMinorGridlines_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package, dateCategories: true);
            chart.XAxis.MajorUnit = 2;
            chart.XAxis.MinorUnit = -1;
            chart.XAxis.AddGridlines(false, true);

            AssertRenders(chart);
        }

        /// <summary>
        /// On a category axis, ExcelChartAxisStandard.MinorUnit is stored as c:tickMarkSkip, the major tick mark interval.
        /// The renderer reads it back as Axis.TickMarksSkipped and uses it as the major unit without a check, so -1 becomes
        /// MajorUnit = -1. Before the minor unit fix this hung in the gridline loop. Now the major gridline positions are empty
        /// and AddGridlines throws an ArgumentOutOfRangeException on points[0]; the major tick marks still loop until the step limit.
        /// ChartAxisRenderer: MajorUnit = Axis.TickMarksSkipped ?? 1, then AddGridlines and AddTickmarksLinear.
        /// </summary>
        [TestMethod]
        [Timeout(TimeoutMs, CooperativeCancellation = false)]
        public void ToSvg_TextCategoryAxisWithNegativeMinorUnitAndMinorGridlines_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package);
            chart.XAxis.MinorUnit = -1;
            chart.XAxis.AddGridlines(false, true);

            AssertRenders(chart);
        }

        /// <summary>
        /// The minor tick marks are stepped with the major time unit. With years that is AddYears((int)0.5), which is AddYears(0),
        /// so the date never moves. The months step handles a unit below 1 as a part of the month; the years step does not.
        /// ChartAxisRenderer.AddTickmarksLinear, the date branch.
        /// </summary>
        [TestMethod]
        [Timeout(TimeoutMs, CooperativeCancellation = false)]
        public void ToSvg_DateAxisInYearsWithMinorUnitBelowOneAndMinorTickMarks_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package, dateCategories: true);
            chart.XAxis.MajorUnit = 1;
            chart.XAxis.MajorTimeUnit = eTimeUnit.Years;
            chart.XAxis.MinorUnit = 0.5;
            chart.XAxis.MinorTickMark = eAxisTickMark.Out;

            AssertRenders(chart);
        }

        /// <summary>Control: the same minor unit below 1 on a date axis in days renders, as the days step is not truncated.</summary>
        [TestMethod]
        [Timeout(TimeoutMs, CooperativeCancellation = false)]
        public void ToSvg_DateAxisInDaysWithMinorUnitBelowOneAndMinorTickMarks_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package, dateCategories: true);
            chart.XAxis.MajorUnit = 2;
            chart.XAxis.MinorUnit = 0.5;
            chart.XAxis.MinorTickMark = eAxisTickMark.Out;

            AssertRenders(chart);
        }

        /// <summary>Control: a minor unit of 0 is caught by the loop's units == 0 check, so this one renders.</summary>
        [TestMethod]
        [Timeout(TimeoutMs, CooperativeCancellation = false)]
        public void ToSvg_ValueAxisWithZeroMinorUnitAndMinorGridlines_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package);
            chart.YAxis.MinorUnit = 0;
            chart.YAxis.AddGridlines(false, true);

            AssertRenders(chart);
        }

        /// <summary>Control: the date chart renders with a whole day as the unit.</summary>
        [TestMethod]
        [Timeout(TimeoutMs, CooperativeCancellation = false)]
        public void ToSvg_DateAxisWithMajorUnitOfOneDay_FinishesWithinTimeout()
        {
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package, dateCategories: true);
            chart.XAxis.MajorUnit = 1;

            AssertRenders(chart);
        }
    }
}
