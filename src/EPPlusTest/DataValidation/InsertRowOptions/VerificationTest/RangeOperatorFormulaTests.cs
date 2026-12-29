using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// Formulas using the range operator must survive inserts, deletes and copies, wherever they are in relation to the change.
    /// </summary>
    [TestClass]
    public class RangeOperatorFormulaTests
    {
        [TestMethod]
        [DataRow("SUM(B$3:B3)", "SUM(B$5:B5)", "SUM(C$3:C3)", "SUM(C$3:C4)")]
        [DataRow("SUM($B$3:B3)", "SUM($B$5:B5)", "SUM($C$3:C3)", "SUM($B$3:C4)")]
        [DataRow("SUM(Sheet1!B$3:B3)", "SUM(Sheet1!B$5:B5)", "SUM(Sheet1!C$3:C3)", "SUM(Sheet1!C$3:C4)")]
        [DataRow("SUM(A3:INDEX(A3:C3,2))", "SUM(A5:INDEX(A5:C5,2))", "SUM(B3:INDEX(B3:D3,2))", "SUM(B4:INDEX(B4:D4,2))")]
        [DataRow("SUM(OFFSET(A3,0,0):B3)", "SUM(OFFSET(A5,0,0):B5)", "SUM(OFFSET(B3,0,0):C3)", "SUM(OFFSET(B4,0,0):C4)")]
        [DataRow("SUM(OFFSET(A3,0,0):OFFSET(B3,1,1))", "SUM(OFFSET(A5,0,0):OFFSET(B5,1,1))", "SUM(OFFSET(B3,0,0):OFFSET(C3,1,1))", "SUM(OFFSET(B4,0,0):OFFSET(C4,1,1))")]
        [DataRow("SUM(A3:INDEX(A3:A9,3):C3)", "SUM(A5:INDEX(A5:A11,3):C5)", "SUM(B3:INDEX(B3:B9,3):D3)", "SUM(B4:INDEX(B4:B10,3):D4)")]
        [DataRow("SUM(A3:total)", "SUM(A5:total)", "SUM(B3:total)", "SUM(B4:total)")]
        [DataRow("SUM(total:B3)", "SUM(total:B5)", "SUM(total:C3)", "SUM(total:C4)")]
        [DataRow("SUM(T[a]:B3)", "SUM(T[a]:B5)", "SUM(T[a]:C3)", "SUM(T[a]:C4)")]
        [DataRow("SUM(A3:B4)", "SUM(A5:B6)", "SUM(B3:C4)", "SUM(B4:C5)")]
        [DataRow("SUM(#REF!,A3)", "SUM(#REF!,A5)", "SUM(#REF!,B3)", "SUM(#REF!,B4)")]
        public void FormulaIsMoved(string formula, string afterInsertRows, string afterInsertColumn, string copied)
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.Names.Add("total", ws.Cells["B7"]);
                ws.Cells["J20"].Value = "a";
                ws.Cells["K20"].Value = "b";
                ws.Tables.Add(ws.Cells["J20:K22"], "T");
                ws.Cells["M40"].Formula = formula;

                // The change is outside of all references, so nothing should happen.
                ws.InsertRow(50, 1);
                ws.DeleteRow(50, 1);
                Assert.AreEqual(formula, ws.Cells["M40"].Formula);

                ws.Cells["M40"].Copy(ws.Cells["N41"]);
                Assert.AreEqual(copied, ws.Cells["N41"].Formula);

                ws.InsertRow(1, 2);
                Assert.AreEqual(afterInsertRows, ws.Cells["M42"].Formula);
                ws.DeleteRow(1, 2);
                Assert.AreEqual(formula, ws.Cells["M40"].Formula);

                ws.InsertColumn(1, 1);
                Assert.AreEqual(afterInsertColumn, ws.Cells["N40"].Formula);
                ws.DeleteColumn(1, 1);
                Assert.AreEqual(formula, ws.Cells["M40"].Formula);
            }
        }

        [TestMethod]
        public void ExpandingRangeStillCalculatesAfterInsert()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["B3"].Value = 1;
                ws.Cells["B4"].Value = 2;
                ws.Cells["C3"].Formula = "SUM(B3:INDEX(B3:B4,2))";
                ws.Cells["D3"].Formula = "SUM(OFFSET(B3,0,0):B4)";

                ws.InsertRow(1, 2);
                ws.Calculate();

                Assert.AreEqual(3d, ws.Cells["C5"].Value);
                Assert.AreEqual(3d, ws.Cells["D5"].Value);
            }
        }
    }
}
