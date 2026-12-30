using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.ConditionalFormatting;
using OfficeOpenXml.ConditionalFormatting.Contracts;
using System.Drawing;
using System.IO;
using System.Linq;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// Copied worksheets lost the style of conditional formatting rules without a dxf id,
    /// and rules copied to another workbook could get the style of another rule.
    /// </summary>
    [TestClass]
    public class SheetCopyConditionalFormattingStyleTests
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

        private static void SetStyle(IExcelConditionalFormattingRule rule, Color color)
        {
            rule.Style.Fill.BackgroundColor.Color = color;
            rule.Style.Font.Bold = true;
            rule.Style.NumberFormat.Format = "0.000";
            rule.Style.Border.Top.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
        }

        private static ExcelPackage CreatePackage()
        {
            var p = new ExcelPackage();
            var cf = p.Workbook.Worksheets.Add("Source").ConditionalFormatting;
            var text = cf.AddContainsText(new ExcelAddress("B2")); text.Text = "x"; SetStyle(text, Color.Red);
            var contains = cf.AddContainsText(new ExcelAddress("C2")); contains.Formula = "$A2"; SetStyle(contains, Color.Lime);
            var notContains = cf.AddNotContainsText(new ExcelAddress("D2")); notContains.Formula = "$A2"; SetStyle(notContains, Color.Blue);
            var begins = cf.AddBeginsWith(new ExcelAddress("E2")); begins.Formula = "$A2"; SetStyle(begins, Color.Orange);
            var expression = cf.AddExpression(new ExcelAddress("F2")); expression.Formula = "$A2=1"; SetStyle(expression, Color.Yellow);
            cf.AddExpression(new ExcelAddress("G2")).Formula = "$A2=2";     // No style
            cf.AddTwoColorScale(new ExcelAddress("H2:H9"));
            cf.AddDatabar(new ExcelAddress("I2:I9"), Color.Green);
            return p;
        }

        private static string[] Describe(ExcelWorksheet ws)
        {
            return ws.ConditionalFormatting.OrderBy(x => x.Address.Address).Select(x =>
                $"{x.Address.Address} {x.Type} priority={x.Priority} color={x.Style.Fill.BackgroundColor?.Color?.ToArgb()} bold={x.Style.Font.Bold} " +
                $"format={x.Style.NumberFormat.Format} border={x.Style.Border.Top.Style} hasStyle={x.Style.HasValue}").ToArray();
        }

        [TestMethod]
        [DataRow(false, false, false)]
        [DataRow(false, false, true)]
        [DataRow(false, true, false)]
        [DataRow(false, true, true)]
        [DataRow(true, false, false)]
        [DataRow(true, false, true)]
        [DataRow(true, true, false)]
        [DataRow(true, true, true)]
        public void CopiedWorksheetHasTheSameStyles(bool isLoaded, bool toOtherWorkbook, bool isChanged)
        {
            var source = CreatePackage();
            if (isLoaded) source = SaveAndLoad(source);
            var ws = source.Workbook.Worksheets[0];
            if (isChanged) ws.ConditionalFormatting.Single(x => x.Address.Address == "F2").Style.Fill.BackgroundColor.Color = Color.Magenta;
            var expected = Describe(ws);

            var target = source;
            if (toOtherWorkbook)
            {
                target = new ExcelPackage();
                var own = target.Workbook.Worksheets.Add("Own").ConditionalFormatting.AddExpression(new ExcelAddress("A1"));
                own.Formula = "TRUE";
                own.Style.Fill.BackgroundColor.Color = Color.Black;
                target = SaveAndLoad(target);       // Has a style with the same dxf id as the first rule
            }

            var copy = target.Workbook.Worksheets.Add("Copy", ws);
            CollectionAssert.AreEqual(expected, Describe(copy));
            CollectionAssert.AreEqual(expected, Describe(ws));

            using (var saved = SaveAndLoad(target))
            {
                CollectionAssert.AreEqual(expected, Describe(saved.Workbook.Worksheets["Copy"]));
                if (toOtherWorkbook)
                {
                    Assert.AreEqual(Color.Black.ToArgb(), saved.Workbook.Worksheets["Own"].ConditionalFormatting[0].Style.Fill.BackgroundColor.Color.Value.ToArgb());
                }
            }
            source.Dispose();
        }

        [TestMethod]
        public void ChangingTheCopyDoesNotChangeTheSource()
        {
            using (var p = CreatePackage())
            {
                var ws = p.Workbook.Worksheets[0];
                var copy = p.Workbook.Worksheets.Add("Copy", ws);

                copy.ConditionalFormatting[0].Style.Fill.BackgroundColor.Color = Color.Black;

                Assert.AreEqual(Color.Red.ToArgb(), ws.ConditionalFormatting[0].Style.Fill.BackgroundColor.Color.Value.ToArgb());
            }
        }
    }
}
