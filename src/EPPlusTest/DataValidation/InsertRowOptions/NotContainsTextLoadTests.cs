using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.ConditionalFormatting;
using System.IO;
using System.Linq;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// Loaded "does not contain" rules got the type ContainsText. They were saved with that type and became the opposite rule the next time.
    /// </summary>
    [TestClass]
    public class NotContainsTextLoadTests
    {
        private static ExcelPackage SaveAndLoad(ExcelPackage p)
        {
            using (p)
            {
                var ms = new MemoryStream();
                p.SaveAs(ms);
                return new ExcelPackage(ms);
            }
        }

        private static ExcelPackage CreatePackage(bool useFormula)
        {
            var p = new ExcelPackage();
            var ws = p.Workbook.Worksheets.Add("Sheet1");
            ws.Cells["B2"].Value = "has x";
            ws.Cells["B3"].Value = "none";
            var rule = ws.ConditionalFormatting.AddNotContainsText(new ExcelAddress("B2:B3"));
            if (useFormula) rule.Formula = "$A2"; else rule.Text = "x";
            return p;
        }

        private static void AssertIsNotContains(ExcelPackage p, string address, string formula)
        {
            var rule = (ExcelConditionalFormattingRule)p.Workbook.Worksheets[0].ConditionalFormatting.Single();
            Assert.AreEqual(eExcelConditionalFormattingRuleType.NotContainsText, rule.Type);
            Assert.AreEqual(eExcelConditionalFormattingOperatorType.NotContains, rule.Operator);
            Assert.IsNotNull(rule.As.NotContainsText);
            Assert.IsNull(rule.As.ContainsText);
            Assert.AreEqual(address, rule.Address.Address);
            Assert.AreEqual(formula, rule._formula);
        }

        [TestMethod]
        [DataRow(false, "ISERROR(SEARCH(\"x\",B2))")]
        [DataRow(true, "ISERROR(SEARCH($A2,B2))")]
        public void RuleIsUnchangedAfterSeveralSaves(bool useFormula, string formula)
        {
            var p = CreatePackage(useFormula);
            for (var i = 0; i < 3; i++)
            {
                p = SaveAndLoad(p);
                AssertIsNotContains(p, "B2:B3", formula);
            }
            p.Dispose();
        }

        [TestMethod]
        [DataRow(false, "ISERROR(SEARCH(\"x\",B2))")]
        [DataRow(true, "ISERROR(SEARCH($A2,B2))")]
        public void RuleSavedWithTheWrongTypeIsRecognised(bool useFormula, string formula)
        {
            var p = CreatePackage(useFormula);
            p.Workbook.Worksheets[0].ConditionalFormatting[0].Type = eExcelConditionalFormattingRuleType.ContainsText;   // Written by earlier versions
            p = SaveAndLoad(p);
            AssertIsNotContains(p, "B2:B3", formula);
            p = SaveAndLoad(p);
            AssertIsNotContains(p, "B2:B3", formula);
            p.Dispose();
        }

        [TestMethod]
        public void LoadedTextRuleHighlightsCellsWithoutTheText()
        {
            using (var p = SaveAndLoad(SaveAndLoad(CreatePackage(false))))
            {
                var rule = (ExcelConditionalFormattingRule)p.Workbook.Worksheets[0].ConditionalFormatting[0];
                Assert.IsFalse(rule.ShouldApplyToCell(new ExcelAddress("B2")));
                Assert.IsTrue(rule.ShouldApplyToCell(new ExcelAddress("B3")));
            }
        }

        [TestMethod]
        public void ContainsRulesAreStillContainsRules()
        {
            var p = new ExcelPackage();
            var ws = p.Workbook.Worksheets.Add("Sheet1");
            ws.ConditionalFormatting.AddContainsText(new ExcelAddress("B2")).Text = "x";
            ws.ConditionalFormatting.AddContainsText(new ExcelAddress("B3")).Formula = "$A3";
            using (p = SaveAndLoad(SaveAndLoad(p)))
            {
                var rules = p.Workbook.Worksheets[0].ConditionalFormatting;
                Assert.AreEqual(2, rules.Count);
                Assert.IsTrue(rules.All(x => x.Type == eExcelConditionalFormattingRuleType.ContainsText && x.As.ContainsText != null));
            }
        }
    }
}
