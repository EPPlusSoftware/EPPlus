using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// Formulas when a range of cells is inserted or deleted with ExcelRange.Insert and ExcelRange.Delete, and when errors are copied.
    /// </summary>
    [TestClass]
    public class CellRangeShiftFormulaTests
    {
        private static ExcelWorksheet AddFormula(ExcelPackage p, string formula)
        {
            var ws = p.Workbook.Worksheets.Add("Sheet1");
            ws.Cells["M40"].Formula = formula;
            return ws;
        }

        /// <summary>
        /// Only some of the cells in the row or column are shifted, so the reference stays.
        /// </summary>
        [TestMethod]
        [DataRow("SUM(3:3)")]
        [DataRow("SUM($3:$5)")]
        [DataRow("SUM(A:A)")]
        [DataRow("SUM($A:B)")]
        [DataRow("SUM(Sheet1!3:3)")]
        [DataRow("SUM(Sheet1!A:A)")]
        public void WholeRowAndColumnStayWhenSomeCellsAreShifted(string formula)
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddFormula(p, formula);

                ws.Cells["A1:H1"].Insert(eShiftTypeInsert.Down);
                ws.Cells["A1:A9"].Insert(eShiftTypeInsert.Right);
                ws.Cells["A3:H3"].Delete(eShiftTypeDelete.Up);
                ws.Cells["A1:A9"].Delete(eShiftTypeDelete.Left);

                Assert.AreEqual(formula, ws.Cells["M40"].Formula);
            }
        }

        [TestMethod]
        [DataRow("SUM(3:3)", "SUM(4:4)")]
        [DataRow("SUM(3:$5)", "SUM(4:$6)")]
        [DataRow("SUM(Sheet1!3:3)", "SUM(Sheet1!4:4)")]
        [DataRow("SUM(A:A)", "SUM(A:A)")]
        public void WholeRowMovesWhenTheEntireRowIsShifted(string formula, string expected)
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddFormula(p, formula);

                ws.Cells["1:1"].Insert(eShiftTypeInsert.Down);

                Assert.AreEqual(expected, ws.Cells["M41"].Formula);
            }
        }

        [TestMethod]
        [DataRow("SUM(A:A)", "SUM(B:B)")]
        [DataRow("SUM($A:B)", "SUM($B:C)")]
        [DataRow("SUM(3:3)", "SUM(3:3)")]
        public void WholeColumnMovesWhenTheEntireColumnIsShifted(string formula, string expected)
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddFormula(p, formula);

                ws.Cells["A:A"].Insert(eShiftTypeInsert.Right);

                Assert.AreEqual(expected, ws.Cells["N40"].Formula);
            }
        }

        [TestMethod]
        [DataRow("SUM(A3:C3 B3:D3)", "SUM(A4:C4 B4:D4)")]
        [DataRow("SUM(SINGLE(A3:A5))", "SUM(SINGLE(A4:A6))")]
        [DataRow("SUM(ANCHORARRAY(A3))", "SUM(ANCHORARRAY(A4))")]
        public void FormulaIsMovedByCellInsertAndRowInsert(string formula, string expected)
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddFormula(p, formula);

                ws.Cells["A1:H1"].Insert(eShiftTypeInsert.Down);
                Assert.AreEqual(expected, ws.Cells["M40"].Formula);

                ws.Cells["A1:H1"].Delete(eShiftTypeDelete.Up);
                Assert.AreEqual(formula, ws.Cells["M40"].Formula);

                ws.InsertRow(1, 1);
                Assert.AreEqual(expected, ws.Cells["M41"].Formula);
            }
        }

        [TestMethod]
        [DataRow("SUM(Sheet1!#REF!)", "SUM(Sheet1!#REF!)")]
        [DataRow("SUM('My Sheet'!#REF!,A3)", "SUM('My Sheet'!#REF!,B4)")]
        public void RefErrorWithWorksheetIsCopiedAsError(string formula, string expected)
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddFormula(p, formula);
                p.Workbook.Worksheets.Add("My Sheet");

                ws.Cells["M40"].Copy(ws.Cells["N41"]);

                Assert.AreEqual(expected, ws.Cells["N41"].Formula);
            }
        }
    }
}
