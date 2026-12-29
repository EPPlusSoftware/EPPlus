using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.Functions
{
    [TestClass]
    public class CriteriaNumericTextTests : TestBase
    {
        private static ExcelWorksheet AddSheet(ExcelPackage package)
        {
            var sheet = package.Workbook.Worksheets.Add("Sheet1");
            sheet.Cells["A1"].Value = 1;
            sheet.Cells["A2"].Value = 1;
            sheet.Cells["A3"].Value = "1";
            sheet.Cells["A4"].Value = 2;
            sheet.Cells["A5"].Value = "abc";
            for (var row = 1; row <= 5; row++)
            {
                sheet.Cells[row, 2].Value = row * 10;
            }
            return sheet;
        }

        private static double Calculate(string formula)
        {
            using var package = new ExcelPackage();
            var sheet = AddSheet(package);
            sheet.Cells["D1"].Formula = formula;
            sheet.Calculate();
            return System.Convert.ToDouble(sheet.Cells["D1"].Value);
        }

        [DataTestMethod]
        [DataRow("COUNTIF(A1:A5,\"1\")", 3d)]
        [DataRow("COUNTIF(A1:A5,\"=1\")", 3d)]
        [DataRow("COUNTIF(A1:A5,\"01\")", 3d)]
        [DataRow("COUNTIF(A3,\"=1\")", 1d)]
        [DataRow("COUNTIFS(A1:A5,\"1\")", 3d)]
        [DataRow("COUNTIFS(A1:A5,A3)", 3d)]
        [DataRow("COUNTIFS(A1:A5,\"=1\")", 3d)]
        [DataRow("COUNTIFS(A3,\"1\")", 1d)]
        [DataRow("COUNTIFS(A1:A5,\"1\",B1:B5,\">10\")", 2d)]
        [DataRow("SUMIF(A1:A5,\"1\",B1:B5)", 60d)]
        [DataRow("SUMIFS(B1:B5,A1:A5,\"1\")", 60d)]
        [DataRow("AVERAGEIF(A1:A5,\"=1\",B1:B5)", 20d)]
        [DataRow("AVERAGEIFS(B1:B5,A1:A5,\"1\")", 20d)]
        [DataRow("MAXIFS(B1:B5,A1:A5,\"1\")", 30d)]
        [DataRow("MINIFS(B1:B5,A1:A5,\"=01\")", 10d)]
        public void EqualsShouldMatchNumbersAndNumericText(string formula, double expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("COUNTIF(A1:A5,\"<2\")", 2d)]
        [DataRow("COUNTIF(A1:A5,\"<>1\")", 3d)]
        [DataRow("COUNTIFS(A1:A5,\">=1\")", 3d)]
        [DataRow("SUMIF(A1:A5,\"<>1\",B1:B5)", 120d)]
        [DataRow("SUMIF(A1:A5,\"<2\",B1:B5)", 30d)]
        [DataRow("SUMIF(A3,\">0\",B3)", 0d)]
        [DataRow("SUMIFS(B1:B5,A1:A5,\"<>1\")", 120d)]
        [DataRow("SUMIFS(B1:B5,A1:A5,\"<2\")", 30d)]
        [DataRow("SUMIFS(B1:B5,A1:A5,\"<2020-01-15\")", 70d)]
        [DataRow("AVERAGEIF(A1:A5,\"<2\",B1:B5)", 15d)]
        [DataRow("AVERAGEIFS(B1:B5,A1:A5,\"<>1\")", 40d)]
        [DataRow("MAXIFS(B1:B5,A1:A5,\"<2\")", 20d)]
        [DataRow("MINIFS(B1:B5,A1:A5,\"<>1\")", 30d)]
        public void OtherOperatorsShouldOnlyCompareWithNumbers(string formula, double expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("COUNTIF(A5,0)", 0d)]
        [DataRow("COUNTIF(A5,1)", 0d)]
        [DataRow("COUNTIF(C1,0)", 0d)]
        [DataRow("COUNTIF(A3,1)", 1d)]
        [DataRow("COUNTIF(A4,2)", 1d)]
        public void CountIfShouldNotTreatTextInASingleCellAsZero(string formula, double expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [TestMethod]
        public void SumIfShouldHandleABlankCellAsCriteria()
        {
            Assert.AreEqual(0d, Calculate("SUMIF(A1:A5,C1,B1:B5)"));
        }

        [DataTestMethod]
        [DataRow("nan", 1d)]
        [DataRow("=nan", 1d)]
        [DataRow("<>nan", 4d)]
        public void NanShouldBeText(string criteria, double expected)
        {
            using var package = new ExcelPackage();
            var sheet = AddSheet(package);
            sheet.Cells["A5"].Value = "nan";
            sheet.Cells["D1"].Formula = $"COUNTIF(A1:A5,\"{criteria}\")";
            sheet.Calculate();
            Assert.AreEqual(expected, System.Convert.ToDouble(sheet.Cells["D1"].Value));
        }

        [DataTestMethod]
        [DataRow("COUNTIFS(A1:A5,\"1\")", 3d, "SUMIFS(B1:B5,A1:A5,\"1\")", 60d)]
        [DataRow("SUMIFS(B1:B5,A1:A5,\"1\")", 60d, "COUNTIFS(A1:A5,\"1\")", 3d)]
        [DataRow("AVERAGEIFS(B1:B5,A1:A5,\"<2\")", 15d, "SUMIFS(B1:B5,A1:A5,\"<2\")", 30d)]
        public void ResultShouldNotDependOnTheCalculationOrder(string first, double expectedFirst, string second, double expectedSecond)
        {
            using var package = new ExcelPackage();
            var sheet = AddSheet(package);
            sheet.Cells["D1"].Formula = first;
            sheet.Cells["D2"].Formula = second;
            sheet.Calculate();
            Assert.AreEqual(expectedFirst, System.Convert.ToDouble(sheet.Cells["D1"].Value));
            Assert.AreEqual(expectedSecond, System.Convert.ToDouble(sheet.Cells["D2"].Value));
        }
    }
}
