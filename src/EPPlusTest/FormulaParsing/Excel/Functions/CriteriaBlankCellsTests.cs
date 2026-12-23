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
