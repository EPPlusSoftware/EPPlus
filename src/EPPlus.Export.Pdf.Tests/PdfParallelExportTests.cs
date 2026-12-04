/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/04/2026         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using EPPlus.Export.Pdf.Tests;
using OfficeOpenXml;
using OfficeOpenXml.Export.PdfExport;
using OfficeOpenXml.Export.PdfExport.Settings;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace EPPlusTest.PDF
{
    /// <summary>
    /// Concurrent exports must not share shaping state: every export of the same workbook
    /// should produce the same bytes.
    /// </summary>
    [TestClass]
    public class PdfParallelExportTests : PdfTestBase
    {
        private const int ExportCount = 8;
        private const int Rounds = 3;

        // PDFTest.xlsx has &D and &T in a header, and the document info has creation and
        // modification dates. Pinning the export time keeps the output independent of the clock.
        internal static readonly DateTime FixedExportTime = new DateTime(2026, 1, 2, 3, 4, 5);

        [TestMethod]
        public void ParallelExportsOfSameWorkbookProduceIdenticalPdfTest()
        {
            var reference = Export();

            for (int round = 0; round < Rounds; round++)
            {
                var results = new byte[ExportCount][];
                using (var start = new Barrier(ExportCount))
                {
                    var tasks = new Task[ExportCount];
                    for (int i = 0; i < ExportCount; i++)
                    {
                        int index = i;
                        tasks[i] = Task.Factory.StartNew(() =>
                        {
                            start.SignalAndWait();
                            results[index] = Export();
                        }, TaskCreationOptions.LongRunning);
                    }
                    Task.WaitAll(tasks);
                }

                for (int i = 0; i < ExportCount; i++)
                {
                    var actual = results[i];
                    if (reference.AsSpan().SequenceEqual(actual)) continue;
                    Assert.Fail($"Round {round}, export {i}: PDF differs from the sequential export " +
                                $"(length {actual.Length} vs {reference.Length}). {DescribeFirstDifference(reference, actual)}");
                }
            }
        }

        private static byte[] Export()
        {
            // Each export uses its own package: a package is not meant to be shared between threads.
            using var p = OpenTemplatePackage("PDFTest.xlsx");
            var wb = p.Workbook;
            using var ms = new MemoryStream();
            // Same settings ExcelWorkbook.SaveAsPdf builds, with the export time pinned.
            var settings = GetPdfSettings.BuildBase(wb, wb.Worksheets[wb.View.ActiveTab].PrinterSettings, null);
            settings.ExportTime = FixedExportTime;
            new EPPlusToPdfWriter(settings, wb).Save(ms);
            return ms.ToArray();
        }

        private static string DescribeFirstDifference(byte[] expected, byte[] actual)
        {
            int n = Math.Min(expected.Length, actual.Length);
            int at = 0;
            while (at < n && expected[at] == actual[at]) at++;
            int from = Math.Max(0, at - 40);
            var latin1 = Encoding.GetEncoding("ISO-8859-1");
            string Excerpt(byte[] b) => latin1.GetString(b, from, Math.Min(120, b.Length - from)).Replace("\n", "\\n");
            return $"First difference at offset {at}. Expected: '{Excerpt(expected)}' Actual: '{Excerpt(actual)}'";
        }
    }
}
