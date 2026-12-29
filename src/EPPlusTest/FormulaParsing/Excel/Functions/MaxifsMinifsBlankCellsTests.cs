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

        [DataTestMethod]
        [DataRow("SUMIFS(B4:B10,A2:A8,\"x\")", 90d)]
        [DataRow("AVERAGEIFS(B4:B10,A2:A8,\"x\")", 90d)]
        [DataRow("SUMIFS(B8:B20,A1:A13,\"x\")", 140d)]
        [DataRow("MAXIFS(B4:B10,A2:A8,\"x\")", 90d)]
        [DataRow("MINIFS(B8:B20,A1:A13,\"x\")", 140d)]
        [DataRow("COUNTIFS(A2:A8,\"y\",G4:G10,\"y\")", 1d)]
        [DataRow("COUNTIFS(G4:G10,\"y\",A2:A8,\"y\")", 1d)]
        [DataRow("SUMIF(A2:A8,\"x\",B4:B10)", 90d)]
        [DataRow("SUMIFS(B4:B10,A2:A8,\"y\",G4:G10,\"x\")", 210d)]
        [DataRow("SUMIFS(B4:B10,G4:G10,\"x\",A2:A8,\"y\")", 210d)]
        [DataRow("AVERAGEIFS(B4:B10,A2:A8,\"y\",G4:G10,\"y\")", 80d)]
        [DataRow("SUMIFS(B4:B10,A2:A8,\"y\",G3:G9,\"x\")", 110d)]
        [DataRow("SUM(SUMIFS(B5:B14,A5:A14,{\"x\",\"y\"}))", 1050d)]
        [DataRow("SUM(SUMIFS(B4:B10,A2:A8,{\"x\",\"y\"}))", 380d)]
        [DataRow("SUM(COUNTIFS(A5:A14,{\"x\",\"y\"},G5:G14,\"x\"))", 6d)]
        [DataRow("SUM(COUNTIFS(A5:A14,\"y\",G5:G14,{\"x\",\"y\"}))", 7d)]
        [DataRow("SUMIFS(B5:B14,A5:A14,A6)", 300d)]
        [DataRow("SUM(SUMIFS(B5:B14,A5:A14,A5:A6))", 1050d)]
        [DataRow("SUMIFS(L5:M14,B5:C14,\">50\")", 9500d)]
        [DataRow("SUMIFS(L4:M10,B2:C8,\">50\")", 3400d)]
        [DataRow("COUNTIFS(L5:M14,\">800\",B5:C14,\">50\")", 6d)]
        [DataRow("AVERAGEIFS(L5:M14,B5:C14,\"<50\")", 9500d)]
        [DataRow("MAXIFS(L5:M14,B5:C14,\"<50\")", 14000d)]
        [DataRow("COUNTIFS(A1:A13,\"x\",B2:B14,\">0\",C3:C15,\"<14\")", 2d)]
        [DataRow("SUMIF(A5:A14,\"x\",B5:B14)", 300d)]
        public void CellsWithFormulas(string formula, double expected)
        {
            var sheet = _package.Workbook.Worksheets.Add("Sheet2");
            for (var row = 5; row <= 14; row++)
            {
                sheet.Cells[row, 1].Value = row == 6 || row == 9 || row == 12 ? "x" : "y";
                sheet.Cells[row, 2].Formula = $"C{row}*10";
                sheet.Cells[row, 3].Formula = $"E{row}+1";
                sheet.Cells[row, 5].Value = row;
                sheet.Cells[row, 7].Formula = $"IF(E{row}>8,\"x\",\"y\")";
                sheet.Cells[row, 12].Formula = $"E{row}*100";
                sheet.Cells[row, 13].Formula = $"E{row}*1000";
            }
            sheet.Cells["H10"].Formula = formula;
            sheet.Calculate();
            Assert.AreEqual(expected, sheet.Cells["H10"].Value);
        }

        [DataTestMethod]
        [DataRow("MAXIFS")]
        [DataRow("MINIFS")]
        [DataRow("SUMIFS")]
        [DataRow("AVERAGEIFS")]
        public void MoreValueRangesThanTheCacheCanHold(string function)
        {
            _package.Settings.CalculationCacheSettings.MaxFlattenedRanges = 5;
            var sheet = _package.Workbook.Worksheets.Add("Sheet2");
            for (var col = 1; col <= 40; col++)
            {
                sheet.Cells[1, col].Value = col;
                sheet.Cells[2, col].Value = "x";
                var address = ExcelCellBase.GetAddress(1, col);
                if (col <= 30)
                {
                    sheet.Cells[4, col].Formula = $"{function}({address}:{address},$A$2:$A$2,\"x\")";
                    sheet.Cells[5, col].Formula = $"{function}({address}:{address},$A$2:$A$2,\"x*\")";
                }
                else
                {
                    sheet.Cells[6, col].Formula = $"{function}({address}:{address},$A$2:$A$2,\"x\")";
                }
            }
            sheet.Calculate();
            for (var col = 1; col <= 40; col++)
            {
                foreach (var row in col <= 30 ? new[] { 4, 5 } : new[] { 6 })
                {
                    Assert.AreEqual((double)col, sheet.Cells[row, col].Value, sheet.Cells[row, col].Address);
                }
            }
        }

        [DataTestMethod]
        [DataRow("MINIFS(B1:B40,A1:A40,\"={0}\")", "MAXIFS(B1:B40,A1:A40,\"={0}\")")]
        [DataRow("SUMIFS(B1:B40,A1:A40,\"={0}\")", "COUNTIFS(A1:A40,\"={0}\")*{0}")]
        public void MoreCriteriaThanTheCacheCanHold(string firstFormula, string formula)
        {
            _package.Settings.CalculationCacheSettings.MaxMatchIndexes = 5;
            var sheet = _package.Workbook.Worksheets.Add("Sheet2");
            for (var row = 1; row <= 40; row++)
            {
                sheet.Cells[row, 1].Value = row;
                sheet.Cells[row, 2].Value = row;
                if (row <= 30) sheet.Cells[50 + row, 4].Formula = string.Format(firstFormula, row);
                sheet.Cells[80 + row, 4].Formula = string.Format(formula, row);
            }
            sheet.Calculate();
            for (var row = 1; row <= 40; row++)
            {
                Assert.AreEqual((double)row, sheet.Cells[80 + row, 4].Value, sheet.Cells[80 + row, 4].Address);
            }
        }
    }
}
