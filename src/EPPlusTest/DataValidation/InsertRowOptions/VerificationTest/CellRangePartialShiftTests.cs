using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System;
using System.Linq;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// The two ends of a range, like A3:Z3, must move together when cells are inserted or deleted with ExcelRange.Insert and ExcelRange.Delete.
    /// </summary>
    [TestClass]
    public class CellRangePartialShiftTests
    {
        private static string Shift(string formula, Action<ExcelWorksheet> operation, bool onOtherSheet = false)
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var other = p.Workbook.Worksheets.Add("Other");
                var formulaSheet = onOtherSheet ? other : ws;
                formulaSheet.Cells["AD40"].Formula = formula;

                operation(ws);

                return formulaSheet.Cells["AC39:AE41"].Select(x => x.Formula).Single(x => string.IsNullOrEmpty(x) == false);
            }
        }

        /// <summary>
        /// Confirmed in Excel: SUM(A3:Z3) is unchanged when A1:H1 is inserted with shift down.
        /// </summary>
        [TestMethod]
        [DataRow("SUM(A3:Z3)")]
        [DataRow("SUM($A$3:$Z$3)")]
        [DataRow("SUM(F3:J5)")]
        [DataRow("SUM(Sheet1!A3:Z3)")]
        public void InsertDownKeepsPartlyShiftedRange(string formula)
        {
            Assert.AreEqual(formula, Shift(formula, ws => ws.Cells["A1:H1"].Insert(eShiftTypeInsert.Down)));
        }

        [TestMethod]
        public void InsertDownKeepsPartlyShiftedRangeInOtherWorksheet()
        {
            Assert.AreEqual("SUM(Sheet1!A3:Z3,A3:B3)", Shift("SUM(Sheet1!A3:Z3,A3:B3)", ws => ws.Cells["A1:H1"].Insert(eShiftTypeInsert.Down), true));
        }

        [TestMethod]
        public void InsertRightKeepsPartlyShiftedRange()
        {
            Assert.AreEqual("SUM(C1:C20)", Shift("SUM(C1:C20)", ws => ws.Cells["A1:A9"].Insert(eShiftTypeInsert.Right)));
        }

        [TestMethod]
        [DataRow("SUM(A3:C3)", "SUM(A4:C4)")]
        [DataRow("SUM($A$3:$C$3)", "SUM($A$4:$C$4)")]
        [DataRow("SUM(A$3:A3)", "SUM(A$4:A4)")]
        [DataRow("SUM(A1:H1)", "SUM(A2:H2)")]
        public void InsertDownMovesRangeWhereAllCellsAreShifted(string formula, string expected)
        {
            Assert.AreEqual(expected, Shift(formula, ws => ws.Cells["A1:H1"].Insert(eShiftTypeInsert.Down)));
        }

        [TestMethod]
        [DataRow("SUM(A3:Z3)")]
        [DataRow("SUM(A3:C3)")]
        public void EntireRowMovesTheWholeRange(string formula)
        {
            Assert.AreEqual(formula.Replace("3", "4"), Shift(formula, ws => ws.Cells["A1"].Insert(eShiftTypeInsert.EntireRow)));
        }

        [TestMethod]
        [DataRow("SUM(A3:B4)", "SUM(A3:B3)")]       // First row deleted
        [DataRow("SUM(A2:B3)", "SUM(A2:B2)")]       // Last row deleted
        [DataRow("SUM($A$2:$B$5)", "SUM($A$2:$B$4)")] // A row inside deleted
        [DataRow("SUM(A3:B3)", "SUM(#REF!)")]       // All rows deleted
        [DataRow("SUM(A3:Z4)", "SUM(A3:Z4)")]       // Only some of the columns are shifted
        public void DeleteUpResizesRange(string formula, string expected)
        {
            Assert.AreEqual(expected, Shift(formula, ws => ws.Cells["A3:H3"].Delete(eShiftTypeDelete.Up)));
        }

        /// <summary>
        /// Confirmed in Excel: SUM(A3:Z3) becomes SUM(I3:Z3) when A3:H3 is deleted with shift up.
        /// </summary>
        [TestMethod]
        [DataRow("SUM(A3:Z3)", "A3:H3", "SUM(I3:Z3)")]
        [DataRow("SUM($A$3:$Z$3)", "A3:H3", "SUM($I$3:$Z$3)")]
        [DataRow("SUM(Sheet1!A3:Z3)", "A3:H3", "SUM(Sheet1!I3:Z3)")]
        [DataRow("SUM(Z3:A3)", "A3:H3", "SUM(Z3:I3)")]
        [DataRow("SUM(A3:Z4)", "A2:H5", "SUM(I3:Z4)")]
        [DataRow("SUM(A3:Z3)", "S3:AB3", "SUM(A3:R3)")]     // Last columns deleted
        [DataRow("SUM(A3:Z3)", "C3:H3", "SUM(A3:Z3)")]      // Columns in the middle deleted
        [DataRow("SUM(A3:Z3)", "A1:H1", "SUM(A3:Z3)")]      // Cells above deleted
        [DataRow("SUM(A3:Z4)", "A3:H3", "SUM(A3:Z4)")]      // Only one of two rows deleted
        public void DeleteUpRemovesDeletedColumnsFromRange(string formula, string deleted, string expected)
        {
            Assert.AreEqual(expected, Shift(formula, ws => ws.Cells[deleted].Delete(eShiftTypeDelete.Up)));
        }

        [TestMethod]
        [DataRow("SUM(C3:C20)", "C1:C9", "SUM(C10:C20)")]
        [DataRow("SUM(C3:D20)", "B15:E25", "SUM(C3:D14)")]
        [DataRow("SUM(C3:C20)", "C5:C9", "SUM(C3:C20)")]
        [DataRow("SUM(C3:C20)", "A1:A9", "SUM(C3:C20)")]
        public void DeleteLeftRemovesDeletedRowsFromRange(string formula, string deleted, string expected)
        {
            Assert.AreEqual(expected, Shift(formula, ws => ws.Cells[deleted].Delete(eShiftTypeDelete.Left)));
        }

        [TestMethod]
        [DataRow("SUM(C3:E3)", "SUM(C3:D3)")]
        [DataRow("SUM(A3:C3)", "SUM(A3:B3)")]
        [DataRow("SUM(C3:C5)", "SUM(#REF!)")]
        [DataRow("SUM(C3:E20)", "SUM(C3:E20)")]
        public void DeleteLeftResizesRange(string formula, string expected)
        {
            Assert.AreEqual(expected, Shift(formula, ws => ws.Cells["C1:C9"].Delete(eShiftTypeDelete.Left)));
        }
    }
}
