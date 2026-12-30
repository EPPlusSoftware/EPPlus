using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System.Drawing;
using System.IO;
using System.Linq;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// Styles of conditional formatting rules when a worksheet is copied and when a loaded workbook is saved.
    /// </summary>
    [TestClass]
    public class CopyRuleStylesCompactPitfallTests
    {
        [TestMethod]
        [DataRow(false, false)]
        [DataRow(false, true)]
        [DataRow(true, false)]
        [DataRow(true, true)]
        public void CopiedRulesKeepTheirStyle(bool isLoaded, bool toOtherWorkbook)
        {
            using (var source = CreatePackage(isLoaded, Color.Red, Color.Lime))
            using (var other = CreatePackage(true, Color.Blue, Color.Yellow))
            {
                var target = toOtherWorkbook ? other : source;
                var copy = target.Workbook.Worksheets.Add("Copy", source.Workbook.Worksheets[0]);

                Assert.AreEqual("Red,Lime,Red bold", GetStyles(copy));
                Assert.AreEqual("Red,Lime,Red bold", GetStyles(source.Workbook.Worksheets[0]));
                using (var saved = SaveAndLoad(target))
                {
                    Assert.AreEqual("Red,Lime,Red bold", GetStyles(saved.Workbook.Worksheets["Copy"]));
                }
            }
        }

        [TestMethod]
        public void StyleChangedAfterLoadingIsCopiedToAnotherWorkbook()
        {
            using (var source = CreatePackage(true, Color.Red, Color.Lime))
            using (var target = new ExcelPackage())
            {
                source.Workbook.Worksheets[0].ConditionalFormatting.Single(x => x.Priority == 1).Style.Fill.BackgroundColor.Color = Color.Blue;
                target.Workbook.Worksheets.Add("Copy", source.Workbook.Worksheets[0]);
                using (var saved = SaveAndLoad(target))
                {
                    Assert.AreEqual("Blue,Lime,Red bold", GetStyles(saved.Workbook.Worksheets[0]));
                }
            }
        }

        [TestMethod]
        public void FontChangedAfterLoadingIsSaved()
        {
            using (var p = CreatePackage(true, Color.Red, Color.Lime))
            {
                p.Workbook.Worksheets[0].ConditionalFormatting.Single(x => x.Priority == 1).Style.Font.Italic = true;
                using (var saved = SaveAndLoad(p))
                {
                    Assert.AreEqual("Red italic,Lime,Red bold", GetStyles(saved.Workbook.Worksheets[0]));
                }
            }
        }

        [TestMethod]
        public void NumberFormatIsKeptWhenALoadedWorkbookIsSaved()
        {
            using (var p = CreatePackage(false, Color.Red, Color.Lime))
            {
                // Same fill as the first rule.
                var format = p.Workbook.Worksheets[0].ConditionalFormatting.AddExpression("B2");
                format.Formula = "$A2=3";
                format.Style.Fill.BackgroundColor.Color = Color.Red;
                format.Style.NumberFormat.Format = "0.000";
                using (var loaded = SaveAndLoad(p))
                using (var saved = SaveAndLoad(loaded))
                {
                    Assert.AreEqual("Red,Lime,Red bold,Red 0.000", GetStyles(saved.Workbook.Worksheets[0]));
                }
            }
        }

        private static ExcelPackage CreatePackage(bool isLoaded, Color expressionColor, Color textColor)
        {
            var p = new ExcelPackage();
            var cf = p.Workbook.Worksheets.Add("Sheet1").ConditionalFormatting;
            var expression = cf.AddExpression("B2");
            expression.Formula = "$A2=1";
            expression.Style.Fill.BackgroundColor.Color = expressionColor;
            // A text rule using a cell reference is saved with its style in the extLst, not with a dxf id.
            var text = cf.AddContainsText("B2");
            text.Formula = "$A2";
            text.Style.Fill.BackgroundColor.Color = textColor;
            // Same fill as the first rule.
            var bold = cf.AddExpression("B2");
            bold.Formula = "$A2=2";
            bold.Style.Fill.BackgroundColor.Color = expressionColor;
            bold.Style.Font.Bold = true;
            return isLoaded ? SaveAndLoad(p) : p;
        }

        private static ExcelPackage SaveAndLoad(ExcelPackage p)
        {
            var ms = new MemoryStream();
            p.SaveAs(ms);
            return new ExcelPackage(ms);
        }

        private static string GetStyles(ExcelWorksheet ws)
        {
            var known = new[] { Color.Red, Color.Lime, Color.Blue, Color.Yellow };
            return string.Join(",", ws.ConditionalFormatting.OrderBy(x => x.Priority).Select(x => x.Style).Select(s =>
            {
                var color = s.Fill.BackgroundColor.Color;
                return (color.HasValue ? known.Single(k => k.ToArgb() == color.Value.ToArgb()).Name : "none")
                    + (s.Font.Bold == true ? " bold" : "") + (s.Font.Italic == true ? " italic" : "")
                    + (string.IsNullOrEmpty(s.NumberFormat.Format) ? "" : " " + s.NumberFormat.Format);
            }));
        }
    }
}
