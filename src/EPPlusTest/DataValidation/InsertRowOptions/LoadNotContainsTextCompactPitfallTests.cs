using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.ConditionalFormatting;
using System.IO;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// "Does not contain" rules in workbooks that are loaded and saved again.
    /// </summary>
    [TestClass]
    public class LoadNotContainsTextCompactPitfallTests
    {
        [TestMethod]
        [DataRow(false, "ISERROR(SEARCH(\"x\",B2))")]
        [DataRow(true, "ISERROR(SEARCH($A2,B2))")]
        public void RuleIsUnchangedWhenLoadedAndSavedAgain(bool useCellReference, string expectedFormula)
        {
            using (var p = new ExcelPackage())
            {
                var rule = p.Workbook.Worksheets.Add("Sheet1").ConditionalFormatting.AddNotContainsText("B2");
                if (useCellReference) rule.Formula = "$A2";
                else rule.Text = "x";

                using (var loaded = SaveAndLoad(p))
                using (var loadedAgain = SaveAndLoad(loaded))
                {
                    foreach (var package in new[] { loaded, loadedAgain })
                    {
                        var actual = package.Workbook.Worksheets[0].ConditionalFormatting[0];
                        Assert.AreEqual(eExcelConditionalFormattingRuleType.NotContainsText, actual.Type);
                        Assert.IsNotNull(actual.As.NotContainsText);
                        Assert.AreEqual(expectedFormula, actual._formula);
                    }
                }
            }
        }

        private static ExcelPackage SaveAndLoad(ExcelPackage p)
        {
            var ms = new MemoryStream();
            p.SaveAs(ms);
            return new ExcelPackage(ms);
        }
    }
}
