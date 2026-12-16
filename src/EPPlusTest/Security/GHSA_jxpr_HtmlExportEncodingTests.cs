using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System.IO;

namespace EPPlusTest.Security
{
    /// <summary>
    /// Regression tests for GHSA-jxpr-x56x-3cv5 (unencoded workbook data in the html and css export).
    /// </summary>
    [TestClass]
    public class GHSA_jxpr_HtmlExportEncodingTests : TestBase
    {
        [ClassInitialize]
        public static void Init(TestContext context)
        {
            InitBase();
        }

        private static ExcelPackage RoundTrip(ExcelPackage p)
        {
            return new ExcelPackage(new MemoryStream(p.GetAsByteArray()));
        }

        /// <summary>
        /// GHSA-jxpr-x56x-3cv5: Cell text must be html encoded in the html export.
        /// </summary>
        [TestMethod]
        public void GHSA_jxpr_CellTextIsHtmlEncoded()
        {
            using (var source = new ExcelPackage())
            {
                var ws = source.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1"].Value = "<script>alert(document.domain)</script>";
                ws.Cells["A2"].Value = "\"><img src=x onerror=alert(1)>";
                using (var p = RoundTrip(source))
                {
                    var range = p.Workbook.Worksheets[0].Cells["A1:A2"];
                    var html = range.CreateHtmlExporter().GetHtmlString();
                    Assert.IsFalse(html.Contains("<script>"), html);
                    Assert.IsFalse(html.Contains("<img"), html);
                    Assert.IsTrue(html.Contains("&lt;script&gt;alert(document.domain)&lt;/script&gt;"), html);
                }
            }
        }

        /// <summary>
        /// GHSA-jxpr-x56x-3cv5: Cell text in a table must be html encoded in the html export.
        /// </summary>
        [TestMethod]
        public void GHSA_jxpr_TableCellTextIsHtmlEncoded()
        {
            using (var source = new ExcelPackage())
            {
                var ws = source.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1"].Value = "<b>Header</b>";
                ws.Cells["A2"].Value = "<script>alert(1)</script>";
                ws.Tables.Add(ws.Cells["A1:A2"], "Table1");
                using (var p = RoundTrip(source))
                {
                    var html = p.Workbook.Worksheets[0].Tables[0].CreateHtmlExporter().GetHtmlString();
                    Assert.IsFalse(html.Contains("<script>"), html);
                    Assert.IsFalse(html.Contains("<b>"), html);
                    Assert.IsTrue(html.Contains("&lt;script&gt;alert(1)&lt;/script&gt;"), html);
                }
            }
        }

        /// <summary>
        /// GHSA-jxpr-x56x-3cv5: A rich text font name must not break out of the inline style attribute.
        /// </summary>
        [TestMethod]
        public void GHSA_jxpr_RichTextFontNameCannotBreakOutOfStyleAttribute()
        {
            using (var source = new ExcelPackage())
            {
                var ws = source.Workbook.Worksheets.Add("Sheet1");
                var rt = ws.Cells["A1"].RichText.Add("hello");
                rt.FontName = "Arial\"><img src=x onerror=alert(document.domain)>";
                using (var p = RoundTrip(source))
                {
                    var html = p.Workbook.Worksheets[0].Cells["A1"].CreateHtmlExporter().GetHtmlString();
                    Assert.IsFalse(html.Contains("<img"), html);
                    Assert.IsFalse(html.Contains("Arial\""), html);
                    Assert.IsTrue(html.Contains(">hello</span>"), html);
                }
            }
        }

        /// <summary>
        /// GHSA-jxpr-x56x-3cv5: A style font name must not break out of the css declaration.
        /// </summary>
        [TestMethod]
        public void GHSA_jxpr_StyleFontNameCannotBreakOutOfCssDeclaration()
        {
            using (var source = new ExcelPackage())
            {
                var ws = source.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1"].Value = "x";
                ws.Cells["A1"].Style.Font.Name = "Arial;}body{background:url(javascript:alert(1))}.x{font-family:";
                ws.Cells["A2"].Value = "y";
                ws.Cells["A2"].Style.Font.Name = "Arial</style><script>alert(1)</script>";
                using (var p = RoundTrip(source))
                {
                    var exporter = p.Workbook.Worksheets[0].Cells["A1:A2"].CreateHtmlExporter();
                    var css = exporter.GetCssString();
                    Assert.IsFalse(css.Contains("body{"), css);
                    Assert.IsFalse(css.Contains("</style"), css);
                    Assert.IsFalse(css.Contains("<script"), css);

                    var page = exporter.GetSinglePage();
                    Assert.IsFalse(page.Contains("<script"), page);
                }
            }
        }

        /// <summary>
        /// GHSA-jxpr-x56x-3cv5: Ordinary font names are written unchanged.
        /// </summary>
        [TestMethod]
        public void GHSA_jxpr_PlainFontNamesAreUnchanged()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1"].Value = "x";
                ws.Cells["A1"].Style.Font.Name = "Times New Roman";
                var rt = ws.Cells["A2"].RichText.Add("y");
                rt.FontName = "Segoe UI";
                var exporter = ws.Cells["A1:A2"].CreateHtmlExporter();
                Assert.IsTrue(exporter.GetCssString().Contains("font-family:Times New Roman;"));
                Assert.IsTrue(exporter.GetHtmlString().Contains("font-family:Segoe UI;"));
            }
        }
    }
}
