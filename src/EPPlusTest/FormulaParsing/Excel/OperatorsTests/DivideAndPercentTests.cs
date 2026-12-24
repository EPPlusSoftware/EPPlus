using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.OperatorsTests
{
    [TestClass]
    public class DivideAndPercentTests : TestBase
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
            _sheet.Cells["B1"].Value = 1;
            _sheet.Cells["B2"].Value = ExcelErrorValue.Create(eErrorType.NA);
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
        [DataRow("NA()/2", eErrorType.NA)]
        [DataRow("2/NA()", eErrorType.NA)]
        [DataRow("(1/0)/2", eErrorType.Div0)]
        [DataRow("SQRT(-1)/2", eErrorType.Num)]
        [DataRow("NA()/0", eErrorType.NA)]
        [DataRow("NA()/(1/0)", eErrorType.NA)]
        [DataRow("(1/0)/NA()", eErrorType.Div0)]
        [DataRow("B2/2", eErrorType.NA)]
        [DataRow("SUM(B1:B2/2)", eErrorType.NA)]
        [DataRow("1/0", eErrorType.Div0)]
        [DataRow("\"x\"/2", eErrorType.Value)]
        [DataRow("NA()%", eErrorType.NA)]
        [DataRow("(1/0)%", eErrorType.Div0)]
        [DataRow("1+NA()%", eErrorType.NA)]
        [DataRow("B2%", eErrorType.NA)]
        [DataRow("\"foobar\"%", eErrorType.Value)]
        public void ReturnsError(string formula, eErrorType expected)
        {
            Assert.AreEqual(ExcelErrorValue.Create(expected), Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("IFNA(VLOOKUP(9,A1:A3,1,FALSE)/2,0)", 0d)]
        [DataRow("SUM((A1:A3)%)", 0.06)]
        [DataRow("SUM({1,2,3}%)", 0.06)]
        [DataRow("50%", 0.5)]
        [DataRow("\"50\"%", 0.5)]
        [DataRow("\"50%\"%", 0.005)]
        [DataRow("\"50%\"/2", 0.25)]
        [DataRow("A2%", 0.02)]
        [DataRow("A9%", 0d)]
        [DataRow("-A2%", -0.02)]
        [DataRow("200*10%", 20d)]
        public void ReturnsNumber(string formula, double expected)
        {
            Assert.AreEqual(expected, System.Convert.ToDouble(Calculate(formula)), 1E-12);
        }

        [TestMethod]
        public void PercentOfARangeReturnsAnArray()
        {
            Calculate("(A1:A3)%");
            Assert.AreEqual(0.01, _sheet.Cells["D1"].Value);
            Assert.AreEqual(0.02, _sheet.Cells["D2"].Value);
            Assert.AreEqual(0.03, _sheet.Cells["D3"].Value);
        }
    }
}
