using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System;
using System.IO;
using System.Threading.Tasks;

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
                //No round trip: EPPlus 7.1 does not escape the rich text font name when saving, so the saved package can't be read back.
                var html = ws.Cells["A1"].CreateHtmlExporter().GetHtmlString();
                Assert.IsFalse(html.Contains("<img"), html);
                Assert.IsFalse(html.Contains("Arial\""), html);
                Assert.IsTrue(html.Contains(">hello</span>"), html);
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

        /// <summary>
        /// GHSA-jxpr-x56x-3cv5: Rich text must be html encoded in the html export.
        /// </summary>
        [TestMethod]
        public void GHSA_jxpr_RichTextIsHtmlEncoded()
        {
            using (var source = new ExcelPackage())
            {
                var ws = source.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1"].RichText.Add("<script>alert(1)</script>");
                using (var p = RoundTrip(source))
                {
                    var html = p.Workbook.Worksheets[0].Cells["A1"].CreateHtmlExporter().GetHtmlString();
                    Assert.IsFalse(html.Contains("<script>"), html);
                    Assert.IsTrue(html.Contains("&lt;script&gt;alert(1)&lt;/script&gt;"), html);
                }
            }
        }

        /// <summary>
        /// GHSA-jxpr-x56x-3cv5: Header cell text must be html encoded in the html export.
        /// </summary>
        [TestMethod]
        public void GHSA_jxpr_HeaderTextIsHtmlEncoded()
        {
            using (var source = new ExcelPackage())
            {
                var ws = source.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1"].Value = "<script>alert(1)</script>";
                ws.Cells["A2"].Value = "x";
                using (var p = RoundTrip(source))
                {
                    var exporter = p.Workbook.Worksheets[0].Cells["A1:A2"].CreateHtmlExporter();
                    exporter.Settings.HeaderRows = 1;
                    var html = exporter.GetHtmlString();
                    Assert.IsFalse(html.Contains("<script>"), html);
                    Assert.IsTrue(html.Contains("&lt;script&gt;alert(1)&lt;/script&gt;"), html);
                }
            }
        }

        /// <summary>
        /// GHSA-jxpr-x56x-3cv5: Hyperlink text and url must not break out of the anchor element.
        /// </summary>
        [TestMethod]
        public void GHSA_jxpr_HyperlinkIsHtmlEncoded()
        {
            using (var source = new ExcelPackage())
            {
                var ws = source.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1"].Hyperlink = new ExcelHyperLink("https://example.com/?a=\"><img src=x onerror=alert(1)>", UriKind.Absolute) { Display = "<script>alert(1)</script>" };
                using (var p = RoundTrip(source))
                {
                    var html = p.Workbook.Worksheets[0].Cells["A1"].CreateHtmlExporter().GetHtmlString();
                    Assert.IsFalse(html.Contains("<script>"), html);
                    Assert.IsFalse(html.Contains("<img"), html);
                }
            }
        }

        /// <summary>
        /// GHSA-jxpr-x56x-3cv5: The async html export must encode cell text.
        /// </summary>
        [TestMethod]
        public async Task GHSA_jxpr_CellTextIsHtmlEncodedAsync()
        {
            using (var source = new ExcelPackage())
            {
                var ws = source.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1"].Value = "<script>alert(1)</script>";
                ws.Cells["A2"].RichText.Add("<script>alert(2)</script>");
                using (var p = RoundTrip(source))
                {
                    var html = await p.Workbook.Worksheets[0].Cells["A1:A2"].CreateHtmlExporter().GetHtmlStringAsync();
                    Assert.IsFalse(html.Contains("<script>"), html);
                    Assert.IsTrue(html.Contains("&lt;script&gt;alert(1)&lt;/script&gt;"), html);
                    Assert.IsTrue(html.Contains("&lt;script&gt;alert(2)&lt;/script&gt;"), html);
                }
            }
        }
    }
}
