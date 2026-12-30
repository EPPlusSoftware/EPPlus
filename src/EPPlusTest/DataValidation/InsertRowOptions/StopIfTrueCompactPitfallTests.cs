using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System.IO;
using System.Linq;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// Stop If True for conditional formatting rules saved in the extLst.
    /// </summary>
    [TestClass]
    public class StopIfTrueCompactPitfallTests
    {
        [TestMethod]
        [DataRow(true)]
        [DataRow(false)]
        public void StopIfTrueIsSaved(bool stopIfTrue)
        {
            using (var p = new ExcelPackage())
            {
                var cf = p.Workbook.Worksheets.Add("Sheet1").ConditionalFormatting;
                p.Workbook.Worksheets.Add("Sheet2");
                cf.AddExpression("B2").Formula = "$A2=1";           // Not in the extLst
                cf.AddExpression("B2").Formula = "Sheet2!$A2=1";    // Refers to another worksheet
                cf.AddContainsText("B2").Formula = "$A2";           // Text rule with a cell reference
                foreach (var rule in cf) rule.StopIfTrue = stopIfTrue;

                var ms = new MemoryStream();
                p.SaveAs(ms);
                using (var loaded = new ExcelPackage(ms))
                {
                    var actual = loaded.Workbook.Worksheets[0].ConditionalFormatting.OrderBy(x => x.Priority).Select(x => x.StopIfTrue);
                    CollectionAssert.AreEqual(new[] { stopIfTrue, stopIfTrue, stopIfTrue }, actual.ToArray());
                }
            }
        }
    }
}
