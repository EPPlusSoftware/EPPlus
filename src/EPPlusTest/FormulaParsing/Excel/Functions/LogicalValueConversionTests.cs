using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.Functions
{
    [TestClass]
    public class LogicalValueConversionTests : TestBase
    {
        private ExcelPackage _package;
        private ExcelWorksheet _sheet;

        [TestInitialize]
        public void Initialize()
        {
            _package = new ExcelPackage();
            _sheet = _package.Workbook.Worksheets.Add("Sheet1");
            _sheet.Cells["A1"].Value = 5;
            _sheet.Cells["A2"].Value = true;
            _sheet.Cells["A3"].Value = false;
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
        [DataRow("TRUE&1", "TRUE1")]
        [DataRow("A2&\"\"", "TRUE")]
        [DataRow("\"Paid: \"&(A1>9)", "Paid: FALSE")]
        [DataRow("\"x\"&AND(A1>1,A1<9)", "xTRUE")]
        [DataRow("IF(A2&\"\"=\"TRUE\",\"yes\",\"no\")", "yes")]
        [DataRow("CONCAT(A2,\"a\",A1>9)", "TRUEaFALSE")]
        [DataRow("CONCAT(A2:A3)", "TRUEFALSE")]
        [DataRow("TEXTJOIN(\"-\",TRUE,A2,A1>9)", "TRUE-FALSE")]
        [DataRow("TEXTJOIN(\"-\",TRUE,A2:A3)", "TRUE-FALSE")]
        [DataRow("LEFT(A2,2)", "TR")]
        [DataRow("CONCATENATE(A2,\"a\")", "TRUEa")]
        [DataRow("LOWER(A2)", "true")]
        [DataRow("A1&\"\"", "5")]
        [DataRow("\"x\"&IFERROR(A2,0)", "xTRUE")]
        [DataRow("IFNA(A2,0)&\"\"", "TRUE")]
        [DataRow("IFERROR(1/0,FALSE)&\"\"", "FALSE")]
        [DataRow("\"x\"&INDEX(A1:A3,2)", "xTRUE")]
        [DataRow("\"x\"&CHOOSE(1,A2)", "xTRUE")]
        public void LogicalValuesAreConvertedToUpperCaseText(string formula, string expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("-FALSE&\"\"")]
        [DataRow("-(A1>9)&\"\"")]
        [DataRow("-A3&\"\"")]
        [DataRow("-A20&\"\"")]
        [DataRow("-IFERROR(A3,0)&\"\"")]
        [DataRow("A20*-1&\"\"")]
        [DataRow("CONCAT(-A3)")]
        [DataRow("CONCAT(-A3:A3)")]
        [DataRow("CONCATENATE(-SUM(A20))")]
        public void NegativeZeroIsConvertedToZero(string formula)
        {
            Assert.AreEqual("0", Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("EXACT(A2,\"TRUE\")", true)]
        [DataRow("EXACT(\"FALSE\",A1>9)", true)]
        [DataRow("EXACT(A2,\"True\")", false)]
        [DataRow("+TRUE", true)]
        public void ReturnsLogicalValue(string formula, bool expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("-TRUE", -1d)]
        [DataRow("-FALSE", 0d)]
        [DataRow("--(A1>1)", 1d)]
        [DataRow("-(A1>1)", -1d)]
        [DataRow("--AND(A1>1,A1<9)", 1d)]
        [DataRow("--A2", 1d)]
        [DataRow("LET(x,A1>1,--x)", 1d)]
        [DataRow("IF(--(A1>1)=1,10,20)", 10d)]
        [DataRow("SUMPRODUCT(--(A1:A3&\"\"=\"TRUE\"))", 1d)]
        [DataRow("SUMPRODUCT(--(A1:A3&\"\"=IFERROR(A2,0)&\"\"))", 1d)]
        [DataRow("FIND(\"U\",A2)", 3d)]
        [DataRow("LEN(A2)", 4d)]
        [DataRow("TRUE+TRUE", 2d)]
        public void ReturnsNumber(string formula, double expected)
        {
            var result = Calculate(formula);
            Assert.IsTrue(result is double || result is int, $"{formula} returned {result} ({result?.GetType().Name})");
            Assert.AreEqual(expected, System.Convert.ToDouble(result));
        }
    }
}
