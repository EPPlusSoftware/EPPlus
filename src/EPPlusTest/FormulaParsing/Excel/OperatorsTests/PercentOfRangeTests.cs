using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.OperatorsTests
{
    [TestClass]
    public class PercentOfRangeTests : TestBase
    {
        private ExcelPackage _package;
        private ExcelWorksheet _sheet;

        [TestInitialize]
        public void Initialize()
        {
            _package = new ExcelPackage();
            _sheet = _package.Workbook.Worksheets.Add("Sheet1");
            _sheet.Cells["A1"].Value = 1;
            _sheet.Cells["A2"].Value = 2;
            _sheet.Cells["A3"].Value = 3;
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }

        private object Calculate(string formula)
        {
            _sheet.Cells["D1"].Formula = formula;
            _sheet.Calculate();
            return _sheet.Cells["D1"].Value;
        }

        [DataTestMethod]
        [DataRow("SUM(A1:A3%)", 0.06)]
        [DataRow("SUM(-A1:A3%)", -0.06)]
        [DataRow("SUM(Sheet1!A1:A3%)", 0.06)]
        [DataRow("SUM($A$1:$A$3%)", 0.06)]
        [DataRow("SUM(A1:INDEX(A1:A3,3)%)", 0.06)]
        [DataRow("SUM(A1:A3 A2:A9%)", 0.05)]
        [DataRow("SUM(A1:A3%*100)", 6d)]
        [DataRow("SUM(2*A1:A3%,1)", 1.12)]
        [DataRow("SUMPRODUCT(A1:A3%,A1:A3)", 0.14)]
        [DataRow("SUM(A1:A3*1%)", 0.06)]
        [DataRow("SUM(A1:A3%%)", 0.0006)]
        [DataRow("4^A2%", 1.02811382665607)]
        [DataRow("-A3%", -0.03)]
        [DataRow("1+A3%", 1.03)]
        public void PercentIsAppliedAfterTheRangeOperators(string formula, double expected)
        {
            Assert.AreEqual(expected, System.Convert.ToDouble(Calculate(formula)), 1E-12);
        }

        [TestMethod]
        public void PercentOfARangeWithFormulas()
        {
            _sheet.Cells["E1"].Formula = "SUM(F1:F3%)";
            _sheet.Cells["F1"].Formula = "F2*2";
            _sheet.Cells["F2"].Formula = "F3*2";
            _sheet.Cells["F3"].Formula = "A3";
            _sheet.Calculate();
            Assert.AreEqual(0.21, (double)_sheet.Cells["E1"].Value, 1E-12);
        }
    }
}
