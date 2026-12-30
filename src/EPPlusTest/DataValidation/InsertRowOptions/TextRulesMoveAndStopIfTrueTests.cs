using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.ConditionalFormatting;
using System.IO;
using System.Linq;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// "Ends with" and "does not contain" rules lost their text when they were moved or copied, and the formula was nested in itself.
    /// Stop If True was not saved for rules in the extLst.
    /// </summary>
    [TestClass]
    public class TextRulesMoveAndStopIfTrueTests
    {
        private static readonly string[] Texts = { "x", "say \"hi\"" };

        private static ExcelPackage SaveAndLoad(ExcelPackage p)
        {
            using (p)
            {
                var ms = new MemoryStream();
                p.SaveAs(ms);
                return new ExcelPackage(ms);
            }
        }

        private static ExcelPackage CreatePackage(string text, bool isLoaded)
        {
            var p = new ExcelPackage();
            var cf = p.Workbook.Worksheets.Add("Sheet1").ConditionalFormatting;
            var address = new ExcelAddress("C10");
            cf.AddContainsText(address).Text = text;
            cf.AddNotContainsText(address).Text = text;
            cf.AddBeginsWith(address).Text = text;
            cf.AddEndsWith(address).Text = text;
            return isLoaded ? SaveAndLoad(p) : p;
        }

        private static void AssertRules(ExcelWorksheet ws, string address, string firstCell, string text)
        {
            var t = "\"" + text.Replace("\"", "\"\"") + "\"";
            var rules = ws.ConditionalFormatting;
            Assert.AreEqual(4, rules.Count);
            Assert.IsTrue(rules.All(x => x.Address.Address == address), string.Join(" ", rules.Select(x => x.Address.Address)));
            Assert.AreEqual(text, rules.Single(x => x.As.ContainsText != null).As.ContainsText.Text);
            Assert.AreEqual(text, rules.Single(x => x.As.NotContainsText != null).As.NotContainsText.Text);
            Assert.AreEqual(text, rules.Single(x => x.As.BeginsWith != null).As.BeginsWith.Text);
            Assert.AreEqual(text, rules.Single(x => x.As.EndsWith != null).As.EndsWith.Text);
            CollectionAssert.AreEquivalent(new[]
            {
                $"NOT(ISERROR(SEARCH({t},{firstCell})))",
                $"ISERROR(SEARCH({t},{firstCell}))",
                $"LEFT({firstCell},LEN({t}))={t}",
                $"RIGHT({firstCell},LEN({t}))={t}"
            }, rules.Cast<ExcelConditionalFormattingRule>().Select(x => x._formula).ToArray());
            Assert.IsTrue(rules.Cast<ExcelConditionalFormattingRule>().All(x => x._formula2 == null && x.IsExtLst == false));
        }

        [TestMethod]
        [DataRow(0, false)]
        [DataRow(0, true)]
        [DataRow(1, false)]
        [DataRow(1, true)]
        public void RulesKeepTheirTextWhenRowsAndColumnsAreInsertedAndDeleted(int textIndex, bool isLoaded)
        {
            var text = Texts[textIndex];
            var p = CreatePackage(text, isLoaded);
            var ws = p.Workbook.Worksheets[0];

            ws.InsertRow(5, 2);
            AssertRules(ws, "C12", "C12", text);
            ws.InsertColumn(1, 1);
            AssertRules(ws, "D12", "D12", text);
            ws.DeleteRow(5, 1);
            AssertRules(ws, "D11", "D11", text);
            ws.DeleteColumn(1, 1);
            AssertRules(ws, "C11", "C11", text);

            using (p = SaveAndLoad(p))
            {
                AssertRules(p.Workbook.Worksheets[0], "C11", "C11", text);
            }
        }

        [TestMethod]
        [DataRow(0, false)]
        [DataRow(0, true)]
        [DataRow(1, false)]
        [DataRow(1, true)]
        public void RulesKeepTheirTextWhenCopied(int textIndex, bool isLoaded)
        {
            var text = Texts[textIndex];
            using (var p = CreatePackage(text, isLoaded))
            {
                var ws = p.Workbook.Worksheets[0];

                AssertRules(p.Workbook.Worksheets.Add("Copy", ws), "C10", "C10", text);

                var other = p.Workbook.Worksheets.Add("Other");
                ws.Cells["C10"].Copy(other.Cells["E5"]);
                AssertRules(other, "E5", "E5", text);

                ws.InsertRow(3, 2, 10, eRowCopySettings.ConditionalFormatting);
                AssertRules(ws, "C3:C4,C12", "C3", text);
            }
        }

        [TestMethod]
        [DataRow(true)]
        [DataRow(false)]
        public void StopIfTrueIsSaved(bool stopIfTrue)
        {
            var p = new ExcelPackage();
            var cf = p.Workbook.Worksheets.Add("Sheet1").ConditionalFormatting;
            p.Workbook.Worksheets.Add("Sheet2");
            var address = new ExcelAddress("C10");
            cf.AddContainsText(address).Formula = "$A10";
            cf.AddNotContainsText(address).Formula = "$A10";
            cf.AddBeginsWith(address).Formula = "$A10";
            cf.AddEndsWith(address).Formula = "$A10";
            cf.AddEqual(address).Formula = "Sheet2!A1";         // Another worksheet, so also in the extLst
            cf.AddExpression(address).Formula = "Sheet2!A1=1";
            cf.AddExpression(address).Formula = "A1=1";         // Not in the extLst
            foreach (var rule in cf) rule.StopIfTrue = stopIfTrue;
            Assert.AreEqual(6, cf.Cast<ExcelConditionalFormattingRule>().Count(x => x.IsExtLst));

            using (p = SaveAndLoad(SaveAndLoad(p)))
            {
                var rules = p.Workbook.Worksheets[0].ConditionalFormatting;
                Assert.AreEqual(7, rules.Count);
                Assert.IsTrue(rules.All(x => x.StopIfTrue == stopIfTrue));
            }
        }
    }
}
