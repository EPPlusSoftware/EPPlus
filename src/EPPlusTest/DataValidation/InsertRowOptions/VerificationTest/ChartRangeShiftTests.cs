using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// Inserting or deleting entire rows and columns must move the ranges of every chart that uses the worksheet's data.
    /// </summary>
    [TestClass]
    public class ChartRangeShiftTests
    {
        private static ExcelPackage NewPackage(out ExcelWorksheet ws)
        {
            var p = new ExcelPackage();
            ws = p.Workbook.Worksheets.Add("Sheet1");
            return p;
        }

        [TestMethod]
        public void BubbleSizeIsMoved()
        {
            using (var p = NewPackage(out var ws))
            {
                var serie = (ExcelBubbleChartSerie)ws.Drawings.AddBubbleChart("c", eBubbleChartType.Bubble).Series.Add("B2:B5", "A2:A5", "C2:C5");

                ws.InsertRow(1, 2);
                Assert.AreEqual("Sheet1!B4:B7", serie.Series);
                Assert.AreEqual("Sheet1!C4:C7", serie.BubbleSize);

                ws.DeleteRow(1, 2);
                Assert.AreEqual("Sheet1!B2:B5", serie.Series);
                Assert.AreEqual("Sheet1!C2:C5", serie.BubbleSize);
            }
        }

        [TestMethod]
        public void ComboChartSeriesAreMovedInAllChartTypes()
        {
            using (var p = NewPackage(out var ws))
            {
                var line = ws.Drawings.AddLineChart("c", eLineChartType.Line);
                var s1 = line.Series.Add("B2:B5", "A2:A5");
                var s2 = line.PlotArea.ChartTypes.AddBarChart(eBarChartType.ColumnClustered).Series.Add("C2:C5", "A2:A5");

                ws.InsertRow(3, 2);
                Assert.AreEqual("Sheet1!B2:B7", s1.Series);
                Assert.AreEqual("Sheet1!C2:C7", s2.Series);

                ws.DeleteRow(3, 2);
                Assert.AreEqual("Sheet1!B2:B5", s1.Series);
                Assert.AreEqual("Sheet1!C2:C5", s2.Series);
            }
        }

        [TestMethod]
        public void GroupedChartIsMoved()
        {
            using (var p = NewPackage(out var ws))
            {
                var chart = ws.Drawings.AddLineChart("c", eLineChartType.Line);
                var serie = chart.Series.Add("B2:B5", "A2:A5");
                chart.Group(ws.Drawings.AddShape("s", eShapeStyle.Rect));

                ws.InsertRow(1, 2);
                Assert.AreEqual("Sheet1!B4:B7", serie.Series);

                ws.DeleteRow(1, 2);
                Assert.AreEqual("Sheet1!B2:B5", serie.Series);
            }
        }

        [TestMethod]
        public void ChartOnAnotherWorksheetIsMoved()
        {
            using (var p = NewPackage(out var ws))
            {
                var serie = p.Workbook.Worksheets.Add("Dashboard").Drawings.AddLineChart("c", eLineChartType.Line).Series.Add("Sheet1!B2:B5", "Sheet1!A2:A5");
                serie.HeaderAddress = new ExcelAddressBase("Sheet1!B1");

                ws.InsertRow(1, 2);
                Assert.AreEqual("Sheet1!B4:B7", serie.Series);
                Assert.AreEqual("Sheet1!A4:A7", serie.XSeries);
                Assert.AreEqual("Sheet1!B3", serie.HeaderAddress.FullAddress);

                ws.DeleteRow(1, 2);
                Assert.AreEqual("Sheet1!B2:B5", serie.Series);
                Assert.AreEqual("Sheet1!B1", serie.HeaderAddress.FullAddress);

                ws.InsertColumn(1, 1);
                Assert.AreEqual("Sheet1!C2:C5", serie.Series);

                ws.DeleteColumn(1, 1);
                Assert.AreEqual("Sheet1!B2:B5", serie.Series);
            }
        }

        /// <summary>
        /// The chart is on the changed worksheet, but its data is not.
        /// </summary>
        [TestMethod]
        public void ChartUsingDataOnAnotherWorksheetIsNotMoved()
        {
            using (var p = NewPackage(out var ws))
            {
                p.Workbook.Worksheets.Add("Data");
                var serie = ws.Drawings.AddLineChart("c", eLineChartType.Line).Series.Add("Data!B2:B5", "Data!A2:A5");

                ws.InsertRow(1, 2);
                Assert.AreEqual("Data!B2:B5", serie.Series);
                Assert.AreEqual("Data!A2:A5", serie.XSeries);

                ws.DeleteRow(1, 1);
                Assert.AreEqual("Data!B2:B5", serie.Series);
            }
        }

        [TestMethod]
        public void SeriesWithSeveralAreasMovesOnlyTheAreasBelow()
        {
            using (var p = NewPackage(out var ws))
            {
                var serie = ws.Drawings.AddLineChart("c", eLineChartType.Line).Series.Add("B2:B5", "A2:A5");
                serie.Series = "(Sheet1!$B$2:$B$3,Sheet1!$B$9:$B$10)";

                ws.InsertRow(6, 2);
                Assert.AreEqual("(Sheet1!$B$2:$B$3,Sheet1!$B$11:$B$12)", serie.Series);
            }
        }

        [TestMethod]
        public void WholeColumnAndWholeRowSeriesStayWhole()
        {
            using (var p = NewPackage(out var ws))
            {
                var charts = p.Workbook.Worksheets.Add("Dashboard").Drawings;
                var column = charts.AddLineChart("c1", eLineChartType.Line).Series.Add("Sheet1!B:B", "Sheet1!A:A");
                var row = charts.AddLineChart("c2", eLineChartType.Line).Series.Add("Sheet1!2:2", "Sheet1!1:1");

                ws.InsertRow(1, 2);
                Assert.AreEqual("Sheet1!B:B", column.Series);
                Assert.AreEqual("Sheet1!4:4", row.Series);

                ws.DeleteRow(1, 2);
                Assert.AreEqual("Sheet1!B:B", column.Series);
                Assert.AreEqual("Sheet1!2:2", row.Series);

                ws.InsertColumn(1, 2);
                Assert.AreEqual("Sheet1!D:D", column.Series);
                Assert.AreEqual("Sheet1!2:2", row.Series);

                ws.DeleteColumn(1, 2);
                Assert.AreEqual("Sheet1!B:B", column.Series);
                Assert.AreEqual("Sheet1!2:2", row.Series);
            }
        }

        [TestMethod]
        public void SeriesWithAllDataDeletedIsCleared()
        {
            using (var p = NewPackage(out var ws))
            {
                var serie = (ExcelBubbleChartSerie)p.Workbook.Worksheets.Add("Dashboard").Drawings.AddBubbleChart("c", eBubbleChartType.Bubble).Series.Add("Sheet1!B2:B5", "Sheet1!A2:A5", "Sheet1!C2:C5");

                ws.DeleteRow(1, 10);
                Assert.AreEqual("", serie.Series);
                Assert.AreEqual("", serie.XSeries);
                Assert.AreEqual("", serie.BubbleSize);

                // The cleared series must survive further changes and saving.
                ws.InsertRow(1, 2);
                p.Save();
                Assert.AreEqual("", serie.Series);
            }
        }

        /// <summary>
        /// Without a size range all bubbles get the same size, stored as literals.
        /// </summary>
        [TestMethod]
        public void DeletingTheBubbleSizeColumnReplacesTheRangeWithLiterals()
        {
            using (var p = NewPackage(out var ws))
            {
                var chart = p.Workbook.Worksheets.Add("Dashboard").Drawings.AddBubbleChart("c", eBubbleChartType.Bubble);
                var serie = (ExcelBubbleChartSerie)chart.Series.Add("Sheet1!B2:B5", "Sheet1!A2:A5", "Sheet1!C2:C5");

                ws.DeleteColumn(3, 1);
                Assert.AreEqual("Sheet1!B2:B5", serie.Series);
                Assert.AreEqual("", serie.BubbleSize);

                var size = chart.ChartXml.GetElementsByTagName("c:bubbleSize")[0];
                Assert.AreEqual(1, size.ChildNodes.Count);
                Assert.AreEqual("c:numLit", size.FirstChild.Name);
            }
        }
    }
}
