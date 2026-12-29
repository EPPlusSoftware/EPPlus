using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.Functions
{
    [TestClass]
    public class CriteriaOutsideUsedRangeTests : TestBase
    {
        private static ExcelWorksheet AddSheets(ExcelPackage package)
        {
            var sheet1 = package.Workbook.Worksheets.Add("Sheet1");
            var sheet2 = package.Workbook.Worksheets.Add("Sheet2");
            package.Workbook.Worksheets.Add("Sheet4");
            sheet1.Cells["A1"].Value = "north";
            sheet1.Cells["A2"].Value = "south";
            for (var row = 1; row <= 5; row++)
            {
                sheet1.Cells[row, 2].Value = row * 10;
            }
            sheet2.Cells["A1"].Value = "x";
            sheet2.Cells["B2"].Value = 1;
            return package.Workbook.Worksheets.Add("Sheet3");
        }

        private static double Calculate(string formula)
        {
            using var package = new ExcelPackage();
            var sheet = AddSheets(package);
            sheet.Cells["A1"].Formula = formula;
            sheet.Calculate();
            return System.Convert.ToDouble(sheet.Cells["A1"].Value);
        }

        [DataTestMethod]
        [DataRow("COUNTIFS(Sheet2!A1:A5,\"<>x\")", 4d)]
        [DataRow("COUNTIFS(Sheet2!A1:A5,\"\")", 4d)]
        [DataRow("COUNTIFS(Sheet1!B1:B5,\">20\",Sheet2!A1:A5,\"\")", 3d)]
        [DataRow("COUNTIFS(Sheet2!A1:A5,\"\",Sheet1!B1:B5,\">20\")", 3d)]
        [DataRow("COUNTIFS(Sheet1!A1:A5,\"<>north\",Sheet2!A2:A6,\"<>x\")", 4d)]
        [DataRow("COUNTIFS(Sheet2!A2:A6,\"<>x\",Sheet1!A1:A5,\"<>north\",Sheet1!B1:B5,\"<>30\")", 3d)]
        [DataRow("COUNTIFS(Sheet1!D1:D5,\"\")", 5d)]
        [DataRow("COUNTIFS(Sheet1!D1:D5,\"x\",Sheet1!B1:B5,\"\")", 0d)]
        [DataRow("COUNTIFS(Sheet2!A1:C4,\"<>x\")", 11d)]
        [DataRow("COUNTIFS(Sheet2!A1:C4,\"\",Sheet1!A1:C4,\"\")", 6d)]
        [DataRow("COUNTIFS(Sheet1!A:A,\"<>north\")", 1048575d)]
        [DataRow("COUNTIFS(Sheet1!A:A,\"<>north\",Sheet2!A:A,\"<>x\",Sheet1!B:B,\"\")", 1048571d)]
        [DataRow("COUNTIFS(Sheet4!A:XFD,\"\")", 17179869184d)]
        public void CountIfsShouldCountBlankCellsOutsideTheUsedRange(string formula, double expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("SUMIFS(Sheet1!B1:B5,Sheet2!A1:A5,\"<>x\")", 140d)]
        [DataRow("SUMIFS(Sheet1!B1:B5,Sheet1!D1:D5,\"\")", 150d)]
        [DataRow("SUMIFS(Sheet1!B1:B5,Sheet2!A1:A5,\"\",Sheet1!A1:A5,\"south\")", 20d)]
        [DataRow("SUMIFS(Sheet1!B1:B5,Sheet1!A1:A5,\"<>north\",Sheet2!A2:A6,\"<>x\")", 140d)]
        [DataRow("SUMIFS(Sheet1!A1:C4,Sheet2!A1:C4,\"\")", 80d)]
        [DataRow("SUMIFS(Sheet1!B:B,Sheet2!A:A,\"<>x\",Sheet1!D:D,\"\")", 140d)]
        [DataRow("SUM(SUMIFS(Sheet1!B1:B5,Sheet2!A1:A5,{\"x\",\"\"}))", 150d)]
        [DataRow("AVERAGEIFS(Sheet1!B1:B5,Sheet2!A1:A5,\"<>x\")", 35d)]
        [DataRow("MAXIFS(Sheet1!B1:B5,Sheet2!A1:A5,\"<>x\")", 50d)]
        [DataRow("MINIFS(Sheet1!B1:B5,Sheet2!A1:A5,\"<>x\")", 20d)]
        [DataRow("MINIFS(Sheet1!B:B,Sheet4!A:A,\"\")", 10d)]
        public void ValuesShouldBeIncludedWhenBlankCellsOutsideTheUsedRangeMatch(string formula, double expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("COUNTIFS(Sheet1!A1:A5,\"\")", 3d)]
        [DataRow("COUNTIFS(Sheet2!A1:A5,\"<>\")", 1d)]
        [DataRow("COUNTIFS(Sheet1!D1:D5,\"x\")", 0d)]
        [DataRow("SUMIFS(Sheet1!B1:B5,Sheet1!A1:A5,\"\")", 120d)]
        [DataRow("SUMIFS(Sheet1!B1:B5,Sheet2!A1:A5,\"x\")", 10d)]
        [DataRow("SUMIFS(Sheet1!B1:B5,Sheet1!B1:B5,\">10\",Sheet1!B1:B5,\"<50\")", 90d)]
        public void OtherResultsShouldNotChange(string formula, double expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [TestMethod]
        public void FormulasInTheValueRangeShouldBeCalculatedFirst()
        {
            using var package = new ExcelPackage();
            var sheet = AddSheets(package);
            var sheet1 = package.Workbook.Worksheets["Sheet1"];
            sheet1.Cells["B4"].Formula = "B3+B1";
            sheet1.Cells["B5"].Formula = "SUM(B1:B4)";
            sheet.Cells["A1"].Formula = "SUMIFS(Sheet1!B1:B5,Sheet2!A1:A5,\"<>x\")";
            sheet.Cells["A1"].Calculate();
            Assert.AreEqual(190d, sheet.Cells["A1"].Value);
        }

        [TestMethod]
        public void FormulasInTheSecondCriteriaRangeShouldBeCalculatedFirst()
        {
            using var package = new ExcelPackage();
            var sheet = AddSheets(package);
            package.Workbook.Worksheets["Sheet1"].Cells["B5"].Formula = "SUM(B1:B4)";
            sheet.Cells["A1"].Formula = "COUNTIFS(Sheet2!A1:A5,\"<>x\",Sheet1!B1:B5,\">30\")";
            sheet.Cells["A1"].Calculate();
            Assert.AreEqual(2d, System.Convert.ToDouble(sheet.Cells["A1"].Value));
        }

        [TestMethod]
        public void ResultsShouldBeCorrectWhenTheUsedRangeGrowsDuringTheCalculation()
        {
            using var package = new ExcelPackage();
            var sheet = AddSheets(package);
            sheet.Cells["A1"].Formula = "COUNTIFS(Sheet2!A1:A20,\"<>x\")";
            sheet.Cells["A2"].Formula = "SUMIFS(Sheet1!B1:B20,Sheet2!A1:A20,\"<>x\")";
            package.Workbook.Worksheets["Sheet1"].Cells["F1"].Formula = "SEQUENCE(12)";
            package.Workbook.Worksheets["Sheet2"].Cells["F1"].Formula = "SEQUENCE(15)";
            sheet.Cells["A3"].Formula = "SUM(Sheet1!F1:F12,Sheet2!F1:F15)";
            sheet.Cells["A4"].Formula = "COUNTIFS(Sheet2!A1:A20,\"<>x\")";
            sheet.Cells["A5"].Formula = "SUMIFS(Sheet1!B1:B20,Sheet2!A1:A20,\"<>x\")";
            sheet.Calculate();
            Assert.AreEqual(19d, System.Convert.ToDouble(sheet.Cells["A1"].Value));
            Assert.AreEqual(140d, sheet.Cells["A2"].Value);
            Assert.AreEqual(19d, System.Convert.ToDouble(sheet.Cells["A4"].Value));
            Assert.AreEqual(140d, sheet.Cells["A5"].Value);
        }
    }
}
