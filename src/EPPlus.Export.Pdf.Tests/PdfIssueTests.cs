using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EPPlus.Export.Pdf.Tests
{
    [TestClass]
    public class PdfIssueTests : PdfTestBase
    {
        private static void AssertLooksLikePdf(byte[] bytes)
        {
            Assert.IsTrue(bytes.Length > 0, "PDF output is empty.");
            string head = Encoding.ASCII.GetString(bytes, 0, Math.Min(8, bytes.Length));
            Assert.IsTrue(head.StartsWith("%PDF-"), $"Missing PDF header. Got: '{head}'");
            int tailLen = Math.Min(8, bytes.Length);
            string tail = Encoding.ASCII.GetString(bytes, bytes.Length - tailLen, tailLen);
            Assert.IsTrue(tail.Contains("%%EOF"), "Missing %%EOF trailer marker.");
        }

        [TestMethod]
        public void i2631()
        {
            using var package = new ExcelPackage();
            var ws = package.Workbook.Worksheets.Add("Sheet1");
            ws.Cells["A1"].Value = "Hello";
            ws.Cells["B2"].Value = 42;
            ws.PrinterSettings.PrintArea = ws.Cells["A1:B2"];
            using var singleArea = new MemoryStream();
            package.Workbook.SaveAsPdf(singleArea);
            AssertLooksLikePdf(singleArea.ToArray());
        }
    }
}
