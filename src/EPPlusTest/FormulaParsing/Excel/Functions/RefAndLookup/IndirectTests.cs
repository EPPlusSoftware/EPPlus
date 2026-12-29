using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.Functions.RefAndLookup
{
    [TestClass]
    public class IndirectTests : TestBase
    {
        private ExcelPackage _package;
        private ExcelWorksheet _sheet;

        [TestInitialize]
        public void Initialize()
        {
            _package = new ExcelPackage();
            _sheet = _package.Workbook.Worksheets.Add("Sheet1");
            _sheet.Cells["B1"].Value = 10;
            _sheet.Cells["B2"].Value = 20;
            _sheet.Cells["B3"].Value = 30;
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }

        private object Calculate(string formula, string cell = "D5")
        {
            _sheet.Cells[cell].Formula = formula;
            _sheet.Calculate();
            return _sheet.Cells[cell].Value;
        }

        private void AssertNumber(double expected, string formula, string cell = "D5")
        {
            var result = Calculate(formula, cell);
            Assert.IsNotInstanceOfType(result, typeof(ExcelErrorValue), $"{formula} returned {result}");
            Assert.AreEqual(expected, System.Convert.ToDouble(result), formula);
        }

        private void AssertError(eErrorType expected, string formula, string cell = "D5")
        {
            var result = Calculate(formula, cell);
            Assert.IsInstanceOfType(result, typeof(ExcelErrorValue), $"{formula} returned {result}");
            Assert.AreEqual(expected, ((ExcelErrorValue)result).Type, formula);
        }

        [TestMethod]
        [DataRow("INDIRECT(\"R2C2\",FALSE)", 20)]
        [DataRow("INDIRECT(\"r2c2\",0)", 20)]
        [DataRow("INDIRECT(\"R2C2\",)", 20)]
        [DataRow("SUM(INDIRECT(\"R3C2:R1C2\",FALSE))", 60)]
        [DataRow("INDIRECT(\"Sheet1!R2C2\",FALSE)", 20)]
        public void R1C1_AbsoluteReferences(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("INDIRECT(\"R[-1]C[-2]\",FALSE)", "D2", 10)]
        [DataRow("INDIRECT(\"R[1]C[1]\",FALSE)", "A1", 20)]
        [DataRow("INDIRECT(\"RC[-2]\",FALSE)", "D3", 30)]
        [DataRow("INDIRECT(\"RC2\",FALSE)", "D2", 20)]
        [DataRow("INDIRECT(\"R[+1]C[]\",FALSE)", "B1", 20)]
        [DataRow("INDIRECT(\"R[-]C2\",FALSE)", "D2", 20)]
        [DataRow("COLUMN(INDIRECT(\"RC[-4]\",FALSE))", "D5", 16384)]
        [DataRow("COLUMN(INDIRECT(\"RC[-16383]\",FALSE))", "D5", 5)]
        [DataRow("COLUMN(INDIRECT(\"RC[16381]\",FALSE))", "D5", 1)]
        [DataRow("ROW(INDIRECT(\"R[-5]C1\",FALSE))", "D5", 1048576)]
        [DataRow("ROW(INDIRECT(\"R[1048575]C1\",FALSE))", "D5", 4)]
        [DataRow("INDIRECT(\"R[-3]C\",FALSE)", "B5", 20)]
        public void R1C1_RelativeReferences(string formula, string cell, double expected)
        {
            AssertNumber(expected, formula, cell);
        }

        [TestMethod]
        [DataRow("SUM(INDIRECT(\"C2\",FALSE))", 60)]
        [DataRow("SUM(INDIRECT(\"C[-2]\",FALSE))", 60)]
        [DataRow("SUM(INDIRECT(\"R2:R3\",FALSE))", 50)]
        [DataRow("SUM(INDIRECT(\"R[-2]\",FALSE))", 30)]
        [DataRow("ROWS(INDIRECT(\"C2\",FALSE))", ExcelPackage.MaxRows)]
        [DataRow("COLUMNS(INDIRECT(\"R2\",FALSE))", ExcelPackage.MaxColumns)]
        public void R1C1_EntireRowsAndColumns(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("INDIRECT(\"B2\",FALSE)")]
        [DataRow("INDIRECT(\"R0C1\",FALSE)")]
        [DataRow("INDIRECT(\"R1048577C1\",FALSE)")]
        [DataRow("INDIRECT(\"R1C16385\",FALSE)")]
        [DataRow("INDIRECT(\"RC[-16384]\",FALSE)")]
        [DataRow("INDIRECT(\"R[1048576]C\",FALSE)")]
        [DataRow("INDIRECT(\"R[2147483647]C[2147483647]\",FALSE)")]
        [DataRow("INDIRECT(\"R99999999999999999999C1\",FALSE)")]
        [DataRow("INDIRECT(\"NoSheet!R1C1\",FALSE)")]
        [DataRow("INDIRECT(\"R1C1:R2\",FALSE)")]
        public void R1C1_InvalidReferencesShouldReturnRef(string formula)
        {
            AssertError(eErrorType.Ref, formula);
        }

        [TestMethod]
        [DataRow("R[1C1")]
        [DataRow("R-1C1")]
        [DataRow("R1C1x")]
        [DataRow("R1C1:")]
        [DataRow("Sheet1!")]
        public void R1C1_InvalidSyntaxShouldReturnRef(string reference)
        {
            AssertError(eErrorType.Ref, $"INDIRECT(\"{reference}\",FALSE)");
        }

        [TestMethod]
        [DataRow("ROW(INDIRECT(\"R1048576C1\",FALSE))", ExcelPackage.MaxRows)]
        [DataRow("COLUMN(INDIRECT(\"R1C16384\",FALSE))", ExcelPackage.MaxColumns)]
        public void R1C1_WorksheetLimitsAndLeadingZeros(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        public void R1C1_ShouldHandleQuotedSheetName()
        {
            var other = _package.Workbook.Worksheets.Add("My sheet");
            other.Cells["A1"].Value = 7;
            AssertNumber(7, "INDIRECT(\"'My sheet'!R1C1\",FALSE)");
        }

        [TestMethod]
        public void R1C1_ShouldHandleDefinedNamesAndTables()
        {
            _package.Workbook.Names.Add("MyRange", _sheet.Cells["B1:B3"]);
            _sheet.Cells["F1"].Value = "Amount";
            _sheet.Cells["F2"].Value = 1;
            _sheet.Cells["F3"].Value = 2;
            _sheet.Tables.Add(_sheet.Cells["F1:F3"], "Table1");

            AssertNumber(60, "SUM(INDIRECT(\"MyRange\",FALSE))");
            AssertNumber(3, "SUM(INDIRECT(\"Table1[Amount]\",FALSE))");
        }

        [TestMethod]
        public void R1C1_ShouldCalculateReferencedFormulaFirst()
        {
            _sheet.Cells["A1"].Formula = "INDIRECT(\"R1C6\",FALSE)";
            _sheet.Cells["F1"].Formula = "SUM(B1:B3)";
            _sheet.Calculate();
            Assert.AreEqual(60d, _sheet.Cells["A1"].Value);
        }

        [TestMethod]
        [DataRow("ROW(INDIRECT(\"H7\"))", 7)]
        [DataRow("ROWS(INDIRECT(\"H20:H22\"))", 3)]
        [DataRow("SUMPRODUCT(ROW(INDIRECT(\"30:32\")))", 93)]
        [DataRow("ROW(INDIRECT(\"R7C8\",FALSE))", 7)]
        public void BlankCellsShouldKeepTheReference(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("INDIRECT(\"R2C2\")")]
        [DataRow("INDIRECT(\"nosuch\",FALSE)")]
        [DataRow("INDIRECT(\"\")")]
        public void InvalidReferencesShouldReturnRef(string formula)
        {
            AssertError(eErrorType.Ref, formula);
        }

        [TestMethod]
        public void InvalidA1ArgumentShouldReturnValueError()
        {
            AssertError(eErrorType.Value, "INDIRECT(\"R1C1\",\"no\")");
            AssertError(eErrorType.Value, "INDIRECT(\"R1C1\",{FALSE})");
            AssertError(eErrorType.Value, "INDIRECT(\"B2\",\"1\")");
        }

        [TestMethod]
        public void ErrorInA1ArgumentShouldBeReturned()
        {
            AssertError(eErrorType.Div0, "INDIRECT(\"R1C1\",1/0)");
        }

        [TestMethod]
        [DataRow("INDIRECT(\"B2\")", 20)]
        [DataRow("INDIRECT(\"B2\",\"TRUE\")", 20)]
        [DataRow("INDIRECT(\"H7\")", 0)]
        [DataRow("COUNTA(INDIRECT(\"H7\"))", 0)]
        public void A1_ReferencesShouldWork(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        public void BlankCellShouldStillBeBlank()
        {
            Assert.AreEqual(true, Calculate("ISBLANK(INDIRECT(\"H7\"))"));
        }
    }
}
