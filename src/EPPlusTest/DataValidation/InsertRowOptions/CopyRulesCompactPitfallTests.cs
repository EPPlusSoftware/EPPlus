using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.ConditionalFormatting;
using System;
using System.Linq;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// Conditional formatting rules copied with their worksheet or with a range.
    /// </summary>
    [TestClass]
    public class CopyRulesCompactPitfallTests
    {
        [TestMethod]
        [DataRow(true)]     // Begins with
        [DataRow(false)]    // Does not contain
        public void TextRuleWithCellReferenceCanBeCopied(bool beginsWith)
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var address = new ExcelAddress("B2");
                if (beginsWith) ws.ConditionalFormatting.AddBeginsWith(address).Formula = "$A2";
                else ws.ConditionalFormatting.AddNotContainsText(address).Formula = "$A2";

                var copy = p.Workbook.Worksheets.Copy("Sheet1", "Sheet2");

                Assert.AreEqual(ws.ConditionalFormatting[0]._formula, copy.ConditionalFormatting[0]._formula);
                Assert.AreEqual("$A2", copy.ConditionalFormatting[0].Formula);
            }
        }

        [TestMethod]
        public void CopiedDateRuleCanBeEvaluated()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["B2"].Value = DateTime.Today;
                ws.ConditionalFormatting.AddToday(new ExcelAddress("B2"));

                var copy = p.Workbook.Worksheets.Copy("Sheet1", "Sheet2");

                Assert.IsTrue(copy.ConditionalFormatting[0].ShouldApplyToCell(copy.Cells["B2"]));
            }
        }

        [TestMethod]
        public void RuleAddedAfterACopyGetsItsOwnPriority()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.ConditionalFormatting.AddExpression("B2").Formula = "A2=1";
                ws.ConditionalFormatting.AddExpression("B2").Formula = "A2=2";

                var copy = p.Workbook.Worksheets.Copy("Sheet1", "Sheet2");
                copy.ConditionalFormatting.AddExpression("B2").Formula = "A2=3";

                Assert.AreEqual("1,2,3", string.Join(",", copy.ConditionalFormatting.Select(x => x.Priority)));
            }
        }

        [TestMethod]
        public void RulesCopiedWithARangeArePlacedBeforeExistingRules()
        {
            using (var p = new ExcelPackage())
            {
                var source = p.Workbook.Worksheets.Add("Sheet1");
                var target = p.Workbook.Worksheets.Add("Sheet2");
                foreach (var f in new[] { "1", "2" }) source.ConditionalFormatting.AddExpression("B2").Formula = f;
                foreach (var f in new[] { "3", "4", "5" }) target.ConditionalFormatting.AddExpression("D2").Formula = f;

                source.Cells["B2"].Copy(target.Cells["B2"]);
                target.ConditionalFormatting.AddExpression("D2").Formula = "6";

                // Same order as in Excel.
                Assert.AreEqual("1:1,2:2,3:3,4:4,5:5,6:6",
                    string.Join(",", target.ConditionalFormatting.OrderBy(x => x.Priority).Select(x => ((ExcelConditionalFormattingRule)x).Formula + ":" + x.Priority)));
            }
        }
    }
}
