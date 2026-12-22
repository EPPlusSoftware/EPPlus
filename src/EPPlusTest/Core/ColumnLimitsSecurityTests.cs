using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.Packaging;
using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace EPPlusTest.Core
{
    /// <summary>
    /// Column definitions (&lt;cols&gt;) with min/max outside the Excel limits must be clamped on load,
    /// and copying with ExcludeHiddenCells must not expand a column span beyond the source range.
    /// </summary>
    [TestClass]
    public class ColumnLimitsSecurityTests : TestBase
    {
        private const string SheetPartName = "/xl/worksheets/sheet1.xml";

        [TestMethod]
        public void LoadColumns_MaxAboveLimit_IsClamped()
        {
            var package = CreateWorkbookWithCols("<col min=\"1\" max=\"2147483647\" hidden=\"1\" width=\"8\"/>");
            using (var p = new ExcelPackage(new MemoryStream(package)))
            {
                var ws = p.Workbook.Worksheets[0];
                var col = ws.GetValueInner(0, 1) as ExcelColumn;
                Assert.IsNotNull(col);
                Assert.AreEqual(1, col.ColumnMin);
                Assert.AreEqual(ExcelPackage.MaxColumns, col.ColumnMax);
            }
        }

        [TestMethod]
        public void LoadColumns_MinBelowLimit_IsClamped()
        {
            var package = CreateWorkbookWithCols("<col min=\"-5\" max=\"3\" width=\"8\"/>");
            using (var p = new ExcelPackage(new MemoryStream(package)))
            {
                var ws = p.Workbook.Worksheets[0];
                var col = ws.GetValueInner(0, 1) as ExcelColumn;
                Assert.IsNotNull(col);
                Assert.AreEqual(1, col.ColumnMin);
                Assert.AreEqual(3, col.ColumnMax);
            }
        }

        [TestMethod]
        public void LoadColumns_MinAboveLimit_IsClamped()
        {
            var package = CreateWorkbookWithCols("<col min=\"99999\" max=\"99999\" width=\"8\"/>");
            using (var p = new ExcelPackage(new MemoryStream(package)))
            {
                var ws = p.Workbook.Worksheets[0];
                var col = ws.GetValueInner(0, ExcelPackage.MaxColumns) as ExcelColumn;
                Assert.IsNotNull(col);
                Assert.AreEqual(ExcelPackage.MaxColumns, col.ColumnMin);
                Assert.AreEqual(ExcelPackage.MaxColumns, col.ColumnMax);
            }
        }

        [TestMethod]
        public void LoadColumns_MaxBelowMin_IsRaisedToMin()
        {
            var package = CreateWorkbookWithCols("<col min=\"5\" max=\"2\" width=\"8\"/>");
            using (var p = new ExcelPackage(new MemoryStream(package)))
            {
                var ws = p.Workbook.Worksheets[0];
                var col = ws.GetValueInner(0, 5) as ExcelColumn;
                Assert.IsNotNull(col);
                Assert.AreEqual(5, col.ColumnMin);
                Assert.AreEqual(5, col.ColumnMax);
            }
        }

        [TestMethod, Timeout(10000)]
        public void CopyExcludeHiddenCells_HugeHiddenColumnSpan_CompletesAndSkipsHiddenColumns()
        {
            var package = CreateWorkbookWithCols("<col min=\"2\" max=\"2147483647\" hidden=\"1\" width=\"8\"/>");
            using (var p = new ExcelPackage(new MemoryStream(package)))
            {
                var ws = p.Workbook.Worksheets[0];
                ws.Cells["A1:C5"].Copy(ws.Cells["A10"], ExcelRangeCopyOptionFlags.ExcludeHiddenCells);

                //Only column A is visible, so only column A is copied.
                Assert.AreEqual(1D, ws.GetValue(10, 1));
                Assert.AreEqual(5D, ws.GetValue(14, 1));
                Assert.IsNull(ws.GetValue(10, 2));
            }
        }

        [TestMethod]
        public void ColumnMax_AboveMaxColumns_Throws()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var col = ws.Column(1);
                Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => col.ColumnMax = ExcelPackage.MaxColumns + 1);
            }
        }

        [TestMethod]
        public void ColumnMax_BelowColumnMin_Throws()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var col = ws.Column(5);
                Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => col.ColumnMax = 3);
            }
        }

        /// <summary>
        /// Creates a workbook with values in A1:E5 (A1=1..A5=5) and replaces the &lt;cols&gt; element of the sheet with <paramref name="colsInnerXml"/>.
        /// </summary>
        private static byte[] CreateWorkbookWithCols(string colsInnerXml)
        {
            byte[] authored;
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                for (var r = 1; r <= 5; r++)
                {
                    for (var c = 1; c <= 5; c++)
                    {
                        ws.SetValue(r, c, (double)(r * c));
                    }
                }
                ws.Column(2).Width = 12; //Make sure a <cols> element is written.
                authored = p.GetAsByteArray();
            }

            using (var ms = new MemoryStream(authored))
            {
                var zp = new ZipPackage(ms);
                var part = zp.GetPart(new Uri(SheetPartName, UriKind.Relative));
                var s = part.GetStream();
                s.Position = 0;
                var xml = new StreamReader(s, Encoding.UTF8).ReadToEnd();

                var cols = new Regex("<cols>.*?</cols>", RegexOptions.Singleline);
                Assert.IsTrue(cols.IsMatch(xml), "The authored worksheet has no <cols> element.");
                xml = cols.Replace(xml, "<cols>" + colsInnerXml + "</cols>", 1);

                var b = Encoding.UTF8.GetBytes(xml);
                var ws = part.GetStream(FileMode.Create, FileAccess.ReadWrite);
                ws.Write(b, 0, b.Length);

                using (var outStream = new MemoryStream())
                {
                    zp.Save(outStream);
                    return outStream.ToArray();
                }
            }
        }
    }
}
