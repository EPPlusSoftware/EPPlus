using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.Functions
{
    [TestClass]
    public class SingleCellArgumentTests : TestBase
    {
        private ExcelPackage _package;
        private ExcelWorksheet _sheet;

        [TestInitialize]
        public void Initialize()
        {
            _package = new ExcelPackage();
            _sheet = _package.Workbook.Worksheets.Add("Sheet1");
            _sheet.Cells["A1"].Value = 5;
            _sheet.Cells["A2"].Value = 6;
            _sheet.Cells["A3"].Value = 7;
            _sheet.Cells["B1"].Value = 10;
            _sheet.Cells["B2"].Value = 20;
            _sheet.Cells["B3"].Value = 30;
            _sheet.Cells["H2"].Value = 1;
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }

        private object Calculate(string formula)
        {
            _sheet.Cells["H10"].Formula = formula;
            _sheet.Calculate();
            return _sheet.Cells["H10"].Value;
        }

        private void AssertNumber(double expected, string formula)
        {
            var result = Calculate(formula);
            Assert.IsNotInstanceOfType(result, typeof(ExcelErrorValue), $"{formula} returned {result}");
            Assert.AreEqual(expected, System.Convert.ToDouble(result), 1E-10, formula);
        }

        private void AssertError(eErrorType expected, string formula)
        {
            var result = Calculate(formula);
            Assert.IsInstanceOfType(result, typeof(ExcelErrorValue), $"{formula} returned {result}");
            Assert.AreEqual(expected, ((ExcelErrorValue)result).Type, formula);
        }

        [TestMethod]
        [DataRow("SUMIF(A1,5,B1)", 10)]
        [DataRow("SUMIF(H1,\"\",B1)", 10)]
        [DataRow("AVERAGEIF(A1,\">1\",B1)", 10)]
        [DataRow("LOOKUP(5,A1)", 5)]
        [DataRow("LOOKUP(5,A1,B1)", 10)]
        [DataRow("XLOOKUP(5,A1,B1)", 10)]
        [DataRow("XMATCH(5,A1)", 1)]
        [DataRow("SUM(MMULT(A1:A3,B1))", 180)]
        [DataRow("MMULT(A1,B1)", 50)]
        [DataRow("MDETERM(A1)", 5)]
        [DataRow("MINVERSE(A1)", 0.2)]
        [DataRow("XNPV(0.1,A1,B1)", 5)]
        [DataRow("SUM(FREQUENCY(A1,B1))", 1)]
        [DataRow("SORTBY(A1,B1)", 5)]
        [DataRow("TAKE(A1,1)", 5)]
        [DataRow("PROB(A1,H2,5)", 1)]
        public void SingleCellShouldWork(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("AVERAGEIF(A1,6,B1)")]
        [DataRow("XLOOKUP(6,A1,B1)")]
        [DataRow("SLOPE(A1,B1)")]
        [DataRow("STEYX(A1,B1)")]
        [DataRow("LINEST(A1)")]
        [DataRow("LINEST(A1,B1)")]
        [DataRow("LOGEST(A1)")]
        [DataRow("LOGEST(A1,B1)")]
        [DataRow("T.TEST(A1,B1,2,3)")]
        public void SingleCellShouldReturnTheSameAsRangeWithOneCell(string formula)
        {
            _sheet.Cells["D10"].Formula = formula;
            _sheet.Cells["H10"].Formula = formula.Replace("A1", "A1:A1").Replace("B1", "B1:B1");
            _sheet.Calculate();
            var single = _sheet.Cells["D10"].Value;
            var range = _sheet.Cells["H10"].Value;
            Assert.AreEqual(range?.ToString(), single?.ToString(), formula);
        }

        [TestMethod]
        [DataRow("LOOKUP(1,1)", 1)]
        [DataRow("LOOKUP(1,1,3)", 3)]
        [DataRow("MMULT(3,4)", 12)]
        [DataRow("XLOOKUP(1,1,3)", 3)]
        [DataRow("TAKE(1,1,1)", 1)]
        [DataRow("XNPV(0.02,1,1)", 1)]
        public void SingleValueShouldWork(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("MMULT(TRUE,1)")]
        [DataRow("MMULT(\"5\",1)")]
        [DataRow("MDETERM(TRUE)")]
        [DataRow("MINVERSE(\"5\")")]
        [DataRow("MMULT(D1,2)")]
        [DataRow("MMULT(D1:D1,2)")]
        [DataRow("MMULT(E1,2)")]
        public void MatrixFunctionsShouldNotConvertLogicalValuesAndText(string formula)
        {
            _sheet.Cells["D1"].Value = true;
            _sheet.Cells["E1"].Value = "5";
            AssertError(eErrorType.Value, formula);
        }

        [TestMethod]
        [DataRow("LOOKUP(5,A1:A3,E1)", 1)]
        [DataRow("LOOKUP(6,A1:A3,E1)", 2)]
        [DataRow("LOOKUP(7,A1:A3,E1)", 3)]
        [DataRow("LOOKUP(6,A1:A3,B1:B3)", 20)]
        [DataRow("LOOKUP(10,A1:B1,E1)", 2)]
        public void LookupShouldExtendSingleResultCellToTheRight(string formula, double expected)
        {
            _sheet.Cells["E1"].Value = 1;
            _sheet.Cells["F1"].Value = 2;
            _sheet.Cells["G1"].Value = 3;
            _sheet.Cells["E2"].Value = 100;
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("LOOKUP(7,A1:A3,E1)", 300)]
        [DataRow("SUM(LOOKUP({6,7},A1:A3,E1))", 500)]
        [DataRow("LOOKUP(7,A1:A3,E1:E3)", 30)]
        [DataRow("LOOKUP(7,A1:A3,E1:E2)", 30)]
        [DataRow("LOOKUP(7,A1:A3,E1:F1)", 300)]
        [DataRow("LOOKUP(5,A1:A3,E1)", 10)]
        public void LookupShouldCalculateTheResultCellFirst(string formula, double expected)
        {
            _sheet.Cells["D1"].Formula = formula;
            _sheet.Cells["E1:E3"].Formula = "ROW()*10";
            _sheet.Cells["F1"].Formula = "2*100";
            _sheet.Cells["G1"].Formula = "3*100";
            _sheet.Cells["H1"].Formula = "D1";
            _sheet.Cells["D1"].Calculate();
            Assert.AreEqual(expected, _sheet.Cells["D1"].Value, formula);
        }

        [TestMethod]
        [DataRow("LOOKUP(6,A1:A3,{1})", eErrorType.NA)]
        [DataRow("LOOKUP(7,A1:A3,{1,2})", eErrorType.NA)]
        public void LookupShouldReturnErrorForInvalidResultVector(string formula, eErrorType expected)
        {
            AssertError(expected, formula);
        }

        [TestMethod]
        [DataRow("XNPV(0.1,A1,\"x\")", eErrorType.Value)]
        [DataRow("XNPV(0.1,A1:A1,C1:C1)", eErrorType.Value)]
        [DataRow("XNPV(0.1,A1:A3,B1:C1)", eErrorType.Num)]
        [DataRow("XNPV(0.1,A1:A3,B1:B4)", eErrorType.Num)]
        [DataRow("XNPV(0.1,A1,TRUE)", eErrorType.Value)]
        [DataRow("XNPV(0.1,C1,B1)", eErrorType.Value)]
        [DataRow("XNPV(0.1,A1:B1,B1:C1)", eErrorType.Num)]
        [DataRow("XNPV(0.1,A1,-B1)", eErrorType.Num)]
        [DataRow("XNPV(0.1,A1,3000000)", eErrorType.Num)]
        [DataRow("XNPV(0.1,A1:A2,{\"x\";45000;45001})", eErrorType.Num)]
        [DataRow("XNPV(0.1,A1:A3,{\"x\";45000;45001})", eErrorType.Value)]
        [DataRow("XNPV(0.1,C1:C2,B1:B3)", eErrorType.Num)]
        [DataRow("XNPV(0.1,C1:C3,B1:B3)", eErrorType.Value)]
        [DataRow("XNPV(0.1,A1:A2,\"x\")", eErrorType.Value)]
        [DataRow("XNPV(0.1,C1,B1:B2)", eErrorType.Value)]
        public void XnpvShouldReturnErrorForInvalidDates(string formula, eErrorType expected)
        {
            _sheet.Cells["C1"].Value = "text";
            AssertError(expected, formula);
        }

        [TestMethod]
        [DataRow("SUMIF(A1:A3,\">5\",B1)", 50)]
        [DataRow("SUMIF(A1:A3,\">5\",B1:B2)", 50)]
        [DataRow("SUMIF(A1:A2,\">0\",B1:B3)", 30)]
        [DataRow("SUMIF(A:A,\">5\",B1)", 50)]
        [DataRow("SUMIF(A1:B1,\">5\",A2)", 20)]
        [DataRow("AVERAGEIF(A1:A3,\">5\",B1)", 25)]
        public void SumRangeShouldGetTheSizeOfTheCriteriaRange(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("SUMIF(A1:A3,\">5\",B1)", 50)]
        [DataRow("AVERAGEIF(A1:A3,\">5\",B1)", 25)]
        [DataRow("SUMIF(A3,\">5\",B3)", 30)]
        public void SumRangeShouldBeCalculatedFirst(string formula, double expected)
        {
            _sheet.Cells["A1"].Formula = formula.Replace("A1", "D1").Replace("A3", "D3");
            _sheet.Cells["D1"].Value = 5;
            _sheet.Cells["D2"].Value = 6;
            _sheet.Cells["D3"].Value = 7;
            _sheet.Cells["B2"].Formula = "C2*2";
            _sheet.Cells["B3"].Formula = "C3*3";
            _sheet.Cells["C2"].Formula = "5+5";
            _sheet.Cells["C3"].Formula = "5+5";
            _sheet.Calculate();
            Assert.AreEqual(expected, _sheet.Cells["A1"].Value);
        }

        [TestMethod]
        [Timeout(30000)]
        [DataRow("SUMIF(A1:B3,\">6\",E1:E3)", 3000)]
        [DataRow("AVERAGEIF(A1:B3,\">6\",E1:E3)", 3000)]
        [DataRow("SUMIF(A1:B3,\">5\",D1)", 6500)]
        [DataRow("SUMIF(A1:B3,\">5\",D1:E3)", 6500)]
        [DataRow("AVERAGEIF(A1:B3,\">5\",D1:E3)", 1300)]
        [DataRow("SUMIFS(D1:E3,A1:B3,\">5\")", 6500)]
        [DataRow("SUMIFS(D1:E3,A1:B3,\">5\",A1:B3,\"<30\")", 3500)]
        [DataRow("AVERAGEIFS(D1:E3,A1:B3,\">5\")", 1300)]
        [DataRow("COUNTIFS(A1:B3,\">5\",D1:E3,\">0\")", 5)]
        public void FormulasInSumRangeWithSeveralColumnsShouldBeCalculatedFirst(string formula, double expected)
        {
            _sheet.Cells["H1"].Formula = formula;
            _sheet.Cells["D1:D3"].Formula = "ROW()*100";
            _sheet.Cells["E1:E3"].Formula = "ROW()*1000";
            _sheet.Cells["H1"].Calculate();
            Assert.AreEqual(expected, _sheet.Cells["H1"].Value, formula);
        }

        [TestMethod]
        [Timeout(30000)]
        [DataRow("SUMIF(A1:A3,\">5\",XFC1)")]
        [DataRow("SUMIF(A1:A3,\">5\",XFD1)")]
        [DataRow("SUMIF(A1:A3,\">5\",XFC1:XFC3)")]
        [DataRow("SUMIF(A1:B1048576,\">5\",XFD1048575)")]
        [DataRow("SUMIF(A1:A20000,\"<>x\",Z1)")]
        [DataRow("SUMIF(A1:G2000,\"<>x\",L1:L2000)")]
        public void SumRangeOutsideOfTheUsedRangeShouldBeZero(string formula)
        {
            _sheet.Cells["H2000"].Value = 1;
            AssertNumber(0, formula);
        }

        [TestMethod]
        [DataRow("SORTBY(A1:B1,B1,-1)")]
        [DataRow("SORTBY(A1:A3,B1,-1)")]
        public void SortByShouldNotSortARowOrColumnBySingleCell(string formula)
        {
            AssertNumber(5, formula);
        }

        [TestMethod]
        [DataRow("SORTBY(A1:C3,B1)")]
        [DataRow("SORTBY(A1:A3,B1:B2)")]
        [DataRow("SORTBY(A1:A3,B1:B3,1,A1:A2,1)")]
        [DataRow("SORTBY(A1:A3,A1:B3)")]
        public void SortByShouldReturnValueErrorForDifferentSizes(string formula)
        {
            AssertError(eErrorType.Value, formula);
        }

        [TestMethod]
        [DataRow("XLOOKUP(5,A1:A3,B1:B2)")]
        [DataRow("XLOOKUP(5,A1:B1,A2:A3)")]
        [DataRow("XLOOKUP(5,A1,A2:B3)")]
        public void XLookupShouldReturnValueErrorForDifferentSizes(string formula)
        {
            AssertError(eErrorType.Value, formula);
        }

        [TestMethod]
        [DataRow("SUM(XLOOKUP(6,A1:A3,A1:B3))", 26)]
        [DataRow("SUM(XLOOKUP(10,A1:B1,A1:B3))", 60)]
        [DataRow("SUM(XLOOKUP(5,A1,B1:B3))", 60)]
        [DataRow("SUM(XLOOKUP(5,A1,A2:B2))", 26)]
        [DataRow("XLOOKUP(1,(A:A=6)*(B:B=20),B:B)", 20)]
        public void XLookupShouldHandleSizes(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }
    }
}
