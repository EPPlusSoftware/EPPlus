using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System.Linq;

namespace EPPlusTest.FormulaParsing.Excel.Functions
{
    [TestClass]
    public class MaxifsMinifsBlankCellsTests : TestBase
    {
        private ExcelPackage _package;
        private ExcelWorksheet _sheet;

        [TestInitialize]
        public void Initialize()
        {
            _package = new ExcelPackage();
            _sheet = _package.Workbook.Worksheets.Add("Sheet1");
            SetColumn(1, "a", "b", "a", "b", "a");
            SetColumn(2, 1, null, 4, 8, 16);
            SetColumn(3, "x", 2, null, "y", null);
            SetColumn(4, -3, "txt", -1, 5, -2);
            SetColumn(5, 1, null, 3, 4, 5);
            _sheet.Cells["E2"].Formula = "1/0";
            SetColumn(6, true, 0.5, null, null, null);
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }

        private void SetColumn(int column, params object[] values)
        {
            for (var i = 0; i < values.Length; i++)
            {
                if (values[i] != null) _sheet.Cells[i + 1, column].Value = values[i];
            }
        }

        private object Calculate(string formula)
        {
            _sheet.Cells["K1"].Formula = formula;
            _sheet.Calculate();
            return _sheet.Cells["K1"].Value;
        }

        [DataTestMethod]
        [DataRow("MAXIFS(B1:B5,A1:A5,\"b\")", 8d)]
        [DataRow("MINIFS(B1:B5,A1:A5,\"b\")", 8d)]
        [DataRow("SUMIFS(B1:B5,A1:A5,\"b\")", 8d)]
        [DataRow("MAXIFS(B1:B4,A1:A4,\"a\")", 4d)]
        [DataRow("MAXIFS(B:B,A:A,\"b\")", 8d)]
        [DataRow("MAXIFS(B1:B5,C1:C5,\"y\")", 8d)]
        [DataRow("MAXIFS(B1:B5,C1:C5,\"<>x\")", 16d)]
        [DataRow("MINIFS(B1:B5,A1:A5,\"a\",B1:B5,\">1\")", 4d)]
        [DataRow("MAXIFS(B1:B5,A1:A5,\"zzz\")", 0d)]
        [DataRow("MAXIFS(B4,A4,\"b\")", 8d)]
        public void BlankCellsKeepTheirPositions(string formula, double expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("MINIFS(D1:D5,A1:A5,\"b\")", 5d)]
        [DataRow("MAXIFS(D1:D3,A1:A3,\"<>c\")", -1d)]
        [DataRow("MAXIFS(F1:F5,A1:A5,\"<>c\")", 0.5d)]
        [DataRow("MINIFS(F1:F5,A1:A5,\"a\")", 0d)]
        [DataRow("MAXIFS(E1:E5,A1:A5,\"a\")", 5d)]
        public void OnlyNumericValuesAreUsed(string formula, double expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("MAXIFS(E1:E5,A1:A5,\"b\")", eErrorType.Div0)]
        [DataRow("MINIFS(E1:E5,A1:A5,\"b\")", eErrorType.Div0)]
        [DataRow("MAXIFS(B1:B3,A1:A5,\"a\")", eErrorType.Value)]
        [DataRow("MAXIFS(B1:B5,A1:E1,\"a\")", eErrorType.Value)]
        public void ReturnsError(string formula, eErrorType expected)
        {
            Assert.AreEqual(ExcelErrorValue.Create(expected), Calculate(formula));
        }

        [TestMethod]
        public void ArrayAsCriteriaReturnsArray()
        {
            Calculate("MAXIFS(B1:B5,A1:A5,{\"a\",\"b\"})");
            Assert.AreEqual(16d, _sheet.Cells["K1"].Value);
            Assert.AreEqual(8d, _sheet.Cells["L1"].Value);
        }

        [DataTestMethod]
        [DataRow("MAXIFS")]
        [DataRow("SUMIFS")]
        public void AllCriteriaAreUsedWhenThereAreMoreThan15(string function)
        {
            var criteria = string.Join(",", Enumerable.Repeat("A1:A5,\"<>c\"", 15));
            Assert.AreEqual(8d, Calculate($"{function}(B1:B5,{criteria},A1:A5,\"b\")"));
        }

        [DataTestMethod]
        [DataRow("MAXIFS(B3:B6,A2:A5,\"k4\")", 5d)]
        [DataRow("MINIFS(B3:B6,A2:A5,\"k4\")", 5d)]
        [DataRow("SUMIFS(B3:B6,A2:A5,\"k4\")", 5d)]
        [DataRow("AVERAGEIFS(B3:B6,A2:A5,\"k4\")", 5d)]
        [DataRow("MAXIFS(B5:B14,A1:A10,\"k*\")", 7d)]
        public void RangesOnDifferentRowsWhenTheFirstRowsAreBlank(string formula, double expected)
        {
            var sheet = _package.Workbook.Worksheets.Add("Sheet2");
            for (var row = 3; row <= 7; row++)
            {
                sheet.Cells[row, 1].Value = "k" + row;
                sheet.Cells[row, 2].Value = row;
            }
            sheet.Cells["D9"].Formula = formula;
            sheet.Calculate();
            Assert.AreEqual(expected, sheet.Cells["D9"].Value);
        }
    }
}
