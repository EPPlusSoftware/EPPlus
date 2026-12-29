using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing
{
    [TestClass]
    public class DynamicArrayRecalculationTests
    {
        private ExcelPackage _package;
        private ExcelWorksheet _sheet;
        private ExcelWorksheet _sheet2;

        [TestInitialize]
        public void Setup()
        {
            _package = new ExcelPackage();
            _sheet = _package.Workbook.Worksheets.Add("S");
            _sheet2 = _package.Workbook.Worksheets.Add("T");
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }

        [DataTestMethod]
        [Timeout(20000)]
        [DataRow("A5:B6*2", "SUM(S!E1:F6)", "SUM(OFFSET(S!D3,0,0,3,1))")]
        [DataRow("A5:B6*2", "SUM(S!E1:F6)", "SUM(S!D3:D5)")]
        [DataRow("A5:B6*2", "SUM(S!E1:F6)", "S!D4+2")]
        [DataRow("A5:B6*2", "IFERROR(SUM(S!E1:F6),-1)", "SUM(S!D3:D5)")]
        [DataRow("TRANSPOSE(A5:B6)", "SUM(S!E1:F6)", "SUM(S!D3:D5)")]
        [DataRow("SORT(A5:B6)", "SUM(S!E1:F6)", "SUM(S!D3:D5)")]
        [DataRow("SEQUENCE(2,1,B5)", "COUNTA(S!E1:F6)", "SUM(S!D3:D5)")]
        public void BlockedArrayShouldReturnSpillErrorWhenItIsRecalculated(string blockedArray, string arrayReader, string spillReader)
        {
            _sheet.Cells["E4"].Value = 4;
            _sheet.Cells["A2"].Formula = "SUM(E1:E3)+SUM(T!A1:A3)";
            _sheet.Cells["B5"].Formula = "COUNTIF(D6:E8,\">2\")";
            _sheet.Cells["D4"].Formula = "SEQUENCE(3,1,1)";
            _sheet.Cells["E3"].Formula = blockedArray;
            _sheet2.Cells["A1"].Formula = spillReader;
            _sheet2.Cells["A3"].Formula = arrayReader;

            _package.Workbook.Calculate();

            Assert.AreEqual("#SPILL!", _sheet.Cells["E3"].Value.ToString());
            Assert.AreEqual(4, _sheet.Cells["E4"].Value);
            Assert.AreEqual(1d, _sheet.Cells["B5"].GetValue<double>());
            Assert.AreEqual(3d, _sheet.Cells["D6"].GetValue<double>());
            Assert.AreEqual(3d, _sheet2.Cells["A1"].GetValue<double>());
        }

        [TestMethod]
        public void BlockedArrayShouldSpillWhenTheBlockingValueIsRemoved()
        {
            _sheet.Cells["A1"].Formula = "SUM(C1:C5)";
            _sheet.Cells["C1"].Formula = "SEQUENCE(3)";
            _sheet.Cells["C3"].Value = 10;
            _package.Workbook.Calculate();
            Assert.AreEqual("#SPILL!", _sheet.Cells["C1"].Value.ToString());

            _sheet.Cells["C3"].Value = null;
            _package.Workbook.Calculate();

            Assert.AreEqual(6d, _sheet.Cells["A1"].GetValue<double>());
            Assert.AreEqual(3d, _sheet.Cells["C3"].GetValue<double>());
        }

        [TestMethod]
        public void ArrayThatBecomesBlockedShouldClearItsPreviousRange()
        {
            _sheet.Cells["A1"].Formula = "SUM(C2:C5)";
            _sheet.Cells["B1"].Value = 3;
            _sheet.Cells["C1"].Formula = "SEQUENCE(B1)";
            _sheet.Cells["C5"].Value = 10;
            _package.Workbook.Calculate();
            Assert.AreEqual(15d, _sheet.Cells["A1"].GetValue<double>());

            _sheet.Cells["B1"].Value = 5;
            _package.Workbook.Calculate();
            Assert.AreEqual("#SPILL!", _sheet.Cells["C1"].Value.ToString());
            Assert.IsNull(_sheet.Cells["C2"].Value);
            Assert.AreEqual(10d, _sheet.Cells["A1"].GetValue<double>());

            _sheet.Cells["B1"].Value = 2;
            _package.Workbook.Calculate();
            Assert.AreEqual(2d, _sheet.Cells["C2"].GetValue<double>());
            Assert.AreEqual(12d, _sheet.Cells["A1"].GetValue<double>());
        }

        [TestMethod]
        [Timeout(20000)]
        public void OtherFormulasShouldBeCalculatedWhenAnArrayDependsOnItsOwnRange()
        {
            _sheet.Cells["F5"].Value = 4;
            _sheet.Cells["A1"].Formula = "IFERROR(SUM(D6:E9),0)";
            _sheet.Cells["B3"].Formula = "SUM(E3:F6)";
            _sheet.Cells["F1"].Formula = "SEQUENCE(MAX(1,B3),1)";
            _sheet.Cells["D4"].Formula = "SEQUENCE(3,1,3)";

            _package.Workbook.Calculate();

            Assert.AreEqual(5d, _sheet.Cells["A1"].GetValue<double>());
            Assert.AreEqual(3d, _sheet.Cells["D4"].GetValue<double>());
        }

        [TestMethod]
        public void ArraysThatDependOnEachOtherShouldBeRecalculated()
        {
            for (var row = 1; row <= 300; row++)
            {
                _sheet.Cells[row, 1].Formula = $"SUM(J{row}:M{row})";
                _sheet.Cells[row, 11].Formula = row == 1 ? "SEQUENCE(1,3,1)" : $"SEQUENCE(1,3,MOD(A{row - 1},7))";
            }

            _package.Workbook.Calculate();

            var expected = 6d;
            for (var row = 1; row <= 300; row++)
            {
                if (row > 1) expected = expected % 7 * 3 + 3;
                Assert.AreEqual(expected, _sheet.Cells[row, 1].GetValue<double>(), $"A{row}");
            }
        }
    }
}
