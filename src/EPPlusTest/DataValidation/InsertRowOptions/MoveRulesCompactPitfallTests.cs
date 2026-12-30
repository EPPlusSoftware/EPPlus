using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// Some conditional formatting rules update their formula when their address is moved.
    /// The references must not be moved once more after that.
    /// </summary>
    [TestClass]
    public class MoveRulesCompactPitfallTests
    {
        [TestMethod]
        public void BlankAndErrorRulesTestTheirOwnCellAfterInsert()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var address = new ExcelAddress("B10");
                ws.ConditionalFormatting.AddContainsBlanks(address);
                ws.ConditionalFormatting.AddContainsErrors(address);

                ws.InsertRow(3, 2);

                Assert.AreEqual("LEN(TRIM(B12))=0", ws.ConditionalFormatting[0].Formula);
                Assert.AreEqual("ISERROR(B12)", ws.ConditionalFormatting[1].Formula);
            }
        }

        [TestMethod]
        public void TextRuleKeepsItsReferenceAfterInsert()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var cf = ws.ConditionalFormatting.AddBeginsWith(new ExcelAddress("B10"));
                cf.Formula = "A10";

                ws.InsertRow(3, 2);

                Assert.AreEqual("A12", cf.Formula);
            }
        }
    }
}
