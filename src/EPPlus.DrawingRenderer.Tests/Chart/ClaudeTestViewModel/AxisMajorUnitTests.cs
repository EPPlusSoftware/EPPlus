using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTestViewModel
{
    /// <summary>
    /// Found with the chart model editor (SvgRenderer ConceptCode): a very small major unit on the value axis makes
    /// ToSvg run for what seems like forever, as the renderer makes one gridline and tick label per unit.
    /// </summary>
    [TestClass]
    public class AxisMajorUnitTests
    {
        static ExcelChart CreateColumnChart(ExcelPackage package)
        {
            var ws = package.Workbook.Worksheets.Add("Data");
            for (var row = 1; row <= 5; row++)
            {
                ws.Cells[row, 1].Value = $"Item {row}";
                ws.Cells[row, 2].Value = row * 50;
            }
            var chart = ws.Drawings.AddBarChart("Chart", eBarChartType.ColumnClustered);
            chart.Series.Add("B1:B5", "A1:A5");
            chart.SetPosition(0, 0, 3, 0);
            chart.SetSize(600, 400);
            return chart;
        }

        /// <summary>
        /// The axis goes from 0 to 300, so a major unit of 0.0000001 asks for 3 000 000 000 gridlines.
        /// The renderer should cap them or fall back to an automatic unit, as Excel does, and finish quickly.
        /// Fails by timing out until that is fixed. The timeout can not stop the render, so the test host
        /// keeps a busy thread until it exits.
        /// </summary>
        [TestMethod]
        [Timeout(5000, CooperativeCancellation = false)]
        public void ToSvg_ValueAxisWithTinyMajorUnit_FinishesWithinTimeout()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package);
            chart.YAxis.MajorUnit = 0.0000001;

            var svg = chart.ToSvg();

            Assert.IsFalse(string.IsNullOrEmpty(svg));
        }

        /// <summary>The same chart with a normal major unit, to show the chart itself renders well within the timeout.</summary>
        [TestMethod]
        [Timeout(5000, CooperativeCancellation = false)]
        public void ToSvg_ValueAxisWithNormalMajorUnit_FinishesWithinTimeout()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using var package = new ExcelPackage();
            var chart = CreateColumnChart(package);
            chart.YAxis.MajorUnit = 50;

            var svg = chart.ToSvg();

            Assert.IsFalse(string.IsNullOrEmpty(svg));
        }
    }
}
