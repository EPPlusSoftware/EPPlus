using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System.Linq;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// The text of conditional formatting text rules when they are moved or copied.
    /// </summary>
    [TestClass]
    public class TextRulesCompactPitfallTests
    {
        [TestMethod]
        [DataRow("InsertRow", "x")]
        [DataRow("CopyWorksheet", "x")]
        [DataRow("CopyRange", "x")]
        [DataRow("InsertRow", "a\"b")]
        [DataRow("CopyWorksheet", "a\"b")]
        [DataRow("CopyRange", "a\"b")]
        public void TextRulesKeepTheirText(string operation, string text)
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.ConditionalFormatting.AddContainsText("B2").Text = text;
                ws.ConditionalFormatting.AddNotContainsText("B2").Text = text;
                ws.ConditionalFormatting.AddBeginsWith("B2").Text = text;
                ws.ConditionalFormatting.AddEndsWith("B2").Text = text;

                var cell = "B2";
                if (operation == "InsertRow")
                {
                    ws.InsertRow(1, 1);
                    cell = "B3";
                }
                else if (operation == "CopyWorksheet")
                {
                    ws = p.Workbook.Worksheets.Copy("Sheet1", "Copy");
                }
                else
                {
                    var target = p.Workbook.Worksheets.Add("Copy");
                    ws.Cells["B2"].Copy(target.Cells["B5"]);
                    ws = target;
                    cell = "B5";
                }

                // Same formulas as in Excel.
                var t = "\"" + text.Replace("\"", "\"\"") + "\"";
                var expected = new[]
                {
                    $"{text}: NOT(ISERROR(SEARCH({t},{cell})))",
                    $"{text}: ISERROR(SEARCH({t},{cell}))",
                    $"{text}: LEFT({cell},LEN({t}))={t}",
                    $"{text}: RIGHT({cell},LEN({t}))={t}"
                };
                var actual = ws.ConditionalFormatting.OrderBy(x => x.Priority).Select(x =>
                    (x.As.ContainsText?.Text ?? x.As.NotContainsText?.Text ?? x.As.BeginsWith?.Text ?? x.As.EndsWith?.Text ?? "(no text)")
                    + ": " + ((OfficeOpenXml.ConditionalFormatting.ExcelConditionalFormattingRule)x)._formula);
                Assert.AreEqual(string.Join("\n", expected), string.Join("\n", actual));
            }
        }
    }
}
