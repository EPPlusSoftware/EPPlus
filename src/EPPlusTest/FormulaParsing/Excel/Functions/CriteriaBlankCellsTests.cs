using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System;

namespace EPPlusTest.FormulaParsing.Excel.Functions
{
    [TestClass]
    public class CriteriaBlankCellsTests : TestBase
    {
        private ExcelPackage _package;
        private ExcelWorksheet _sheet;

        [TestInitialize]
        public void Initialize()
        {
            _package = new ExcelPackage();
            _sheet = _package.Workbook.Worksheets.Add("Sheet1");
            _sheet.Cells["A1"].Value = "x";
            _sheet.Cells["A2"].Value = 2;
            _sheet.Cells["A4"].Value = "y";
            for (var row = 1; row <= 5; row++)
            {
                _sheet.Cells[row, 2].Value = 1 << (row - 1);
            }
            _sheet.Cells["C3"].Value = "x";
            _package.Workbook.Worksheets.Add("Sheet2").Cells["A1"].Value = "x";
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }

        private object Calculate(string formula)
        {
            _sheet.Cells["K1"].Formula = formula;
            _sheet.Calculate();
            return _sheet.Cells["K1"].Value;
        }

        [DataTestMethod]
        [DataRow("COUNTIF(A1:A5,\"<>x\")", 4d)]
        [DataRow("COUNTIF(A1:A5,\"<>2\")", 4d)]
        [DataRow("COUNTIF(A1:A5,\"<>*\")", 3d)]
        [DataRow("COUNTIF(A:A,\"<>x\")", 1048575d)]
        [DataRow("COUNTIF(A1:C5,\"\")", 6d)]
        [DataRow("COUNTIF(A2:C4,\"\")", 3d)]
        [DataRow("COUNTIF(A2:C4,\"=\")", 3d)]
        [DataRow("COUNTIF(D1:D5,\"\")", 5d)]
        [DataRow("COUNTIF(A1:A5,\"<>\")", 3d)]
        [DataRow("COUNTIF(A1:A5,\"*\")", 2d)]
        [DataRow("COUNTIF(A1:A5,\"<5\")", 1d)]
        [DataRow("COUNTIF(A1:A5,0)", 0d)]
        public void CountIf(string formula, double expected)
        {
            Assert.AreEqual(expected, Convert.ToDouble(Calculate(formula)));
        }

        [DataTestMethod]
        [DataRow("SUMIF(A1:A5,\"<>x\",B1:B5)", 30d)]
        [DataRow("SUMIF(A1:A5,\"=\",B1:B5)", 20d)]
        [DataRow("SUMIF(A1:A5,\"\",B1:B5)", 20d)]
        [DataRow("SUMIF(A1:A5,\"<>\",B1:B5)", 11d)]
        [DataRow("SUMIF(A:A,\"<>x\",B:B)", 30d)]
        [DataRow("SUMIF(A1:A3,\"<>x\",B1:B5)", 6d)]
        [DataRow("SUMIF(Sheet2!A1:A5,\"<>x\",B1:B5)", 30d)]
        [DataRow("AVERAGEIF(A1:A5,\"<>x\",B1:B5)", 7.5)]
        [DataRow("AVERAGEIF(A1:A5,\"=\",B1:B5)", 10d)]
        [DataRow("AVERAGEIF(Sheet2!A1:A5,\"<>x\",B1:B5)", 7.5)]
        [DataRow("AVERAGEIF(A1:A5,\"<5\",B1:B5)", 2d)]
        public void SumIfAndAverageIf(string formula, double expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("SUMIF(Sheet2!A1:A5,\"<>x\",Sheet1!C1:C5)", 30d)]
        [DataRow("AVERAGEIF(Sheet2!A1:A5,\"<>x\",Sheet1!C1:C5)", 7.5d)]
        [DataRow("SUMIF(Sheet1!A28:A32,\"<>x\",Sheet1!C1:C5)", 31d)]
        [DataRow("AVERAGEIF(Sheet1!A28:A32,\"<>x\",Sheet1!C1:C5)", 6.2d)]
        [DataRow("SUMIF(Sheet1!A28:A32,\"\",Sheet1!C1:C5)", 31d)]
        [DataRow("SUMIF(Sheet2!A1:B5,\"<>x\",Sheet1!C1:D5)", 3130d)]
        [DataRow("SUMIF(Sheet1!M1:P5,\"<>x\",Sheet1!B1:E5)", 3193d)]
        [DataRow("SUMIF(Sheet2!A:A,\"<>x\",Sheet1!C:C)", 30d)]
        [DataRow("SUMIF(Sheet2!A1:A5,\"<>x\",Sheet1!C1)", 30d)]
        [DataRow("SUMIF(Sheet2!A1:A5,\"<>x\",Sheet1!C1:C2)", 30d)]
        [DataRow("AVERAGEIF(Sheet2!A1:A5,\"<>x\",Sheet1!C1)", 7.5d)]
        [DataRow("SUMIF(Sheet1!A1:B5,\"<>x\",Sheet1!C1:D5)", 3130d)]
        [DataRow("SUMIF(Sheet1!A1:A5,\"y\",Sheet1!C1:C2)", 8d)]
        [DataRow("SUMIF(Sheet1!A1:A5,\"<>x\",Sheet1!C1:C5)", 30d)]
        [DataRow("SUMIF(Sheet2!A1:A5,\"x\",Sheet1!C1:C5)", 1d)]
        [DataRow("SUMIF(Sheet2!A3:A5,\"<>x\",Sheet1!C3:C5)", 28d)]
        [DataRow("SUMIF(Sheet2!A1:A5,\"<>\",Sheet1!C1:C5)", 1d)]
        [DataRow("SUM(SUMIF(Sheet1!A1:A5,{\"x\",\"y\"},Sheet1!C1:C5))", 9d)]
        [DataRow("SUM(SUMIF(Sheet2!A1:A5,{\"x\",\"<>x\"},Sheet1!C1:C5))", 31d)]
        [DataRow("SUM(AVERAGEIF(Sheet1!A1:A5,{\"x\",\"y\"},Sheet1!C1:C5))", 9d)]
        [DataRow("SUMIF(Sheet1!C1:C5,\"<>4\",Sheet1!D1:D5)", 2700d)]
        public void CellsToSumWithFormulas(string formula, double expected)
        {
            for (var row = 1; row <= 5; row++)
            {
                _sheet.Cells[row, 3].Formula = $"E{row}*1";
                _sheet.Cells[row, 4].Formula = $"G{row}*100";
                _sheet.Cells[row, 5].Formula = $"G{row}*1";
                _sheet.Cells[row, 7].Value = 1 << (row - 1);
            }
            _sheet.Cells["N30"].Value = 1;
            var sheet = _package.Workbook.Worksheets.Add("Sheet3");
            sheet.Cells["A1"].Formula = formula;
            sheet.Calculate();
            Assert.AreEqual(expected, sheet.Cells["A1"].Value);
        }

        [DataTestMethod]
        [DataRow("<>x")]
        [DataRow("<>y")]
        [DataRow("=")]
        [DataRow("<>")]
        public void SameResultAsTheFunctionsWithMultipleCriteria(string criteria)
        {
            Assert.AreEqual(Calculate($"SUMIFS(B1:B5,A1:A5,\"{criteria}\")"), Calculate($"SUMIF(A1:A5,\"{criteria}\",B1:B5)"));
            Assert.AreEqual(Calculate($"AVERAGEIFS(B1:B5,A1:A5,\"{criteria}\")"), Calculate($"AVERAGEIF(A1:A5,\"{criteria}\",B1:B5)"));
            Assert.AreEqual(Convert.ToDouble(Calculate($"COUNTIFS(A1:A5,\"{criteria}\")")), Convert.ToDouble(Calculate($"COUNTIF(A1:A5,\"{criteria}\")")));
        }

        [TestMethod]
        public void BlankCellsWithAStyleAreCountedOnce()
        {
            _sheet.Cells["A3"].Style.Fill.PatternType = ExcelFillStyle.Solid;
            Assert.AreEqual(4d, Convert.ToDouble(Calculate("COUNTIF(A1:A5,\"<>x\")")));
            Assert.AreEqual(2d, Convert.ToDouble(Calculate("COUNTIF(A1:A5,\"\")")));
            Assert.AreEqual(30d, Calculate("SUMIF(A1:A5,\"<>x\",B1:B5)"));
        }

        [DataTestMethod]
        [DataRow("COUNTIF(IF(B1:B2=1,B1:B2,C1:C2),2)", eErrorType.Value)]
        [DataRow("AVERAGEIF(C1:C5,\">0\",B1)", eErrorType.Div0)]
        public void ReturnsError(string formula, eErrorType expected)
        {
            Assert.AreEqual(ExcelErrorValue.Create(expected), Calculate(formula));
        }
    }
}
