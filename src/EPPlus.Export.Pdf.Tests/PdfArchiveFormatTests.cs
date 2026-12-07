using EPPlus.Export.Pdf.Tests;
using EPPlus.Graphics.Primitives;
using OfficeOpenXml;
using OfficeOpenXml.Export.PdfExport;
using OfficeOpenXml.Export.PdfExport.Settings;
using System;
using System.IO;
using System.Text;

namespace EPPlusTest.PDF
{
    [TestClass]
    public class PdfArchiveFormatTests : PdfTestBase
    {
        private static readonly DateTime FixedExportTime = new DateTime(2026, 1, 2, 3, 4, 5);

        [TestMethod]
        public void ExportPdfA()
        {
            using var p = OpenTemplatePackage("PDFTest.xlsx");
            var wb = p.Workbook;
            var pdfsettings = new PdfExportSettings();
            pdfsettings.ArchiveFormat = PdfArchiveFormat.PdfA2b;
            var path = _pdfPath + "ArchivedPdfText2.pdf";
            wb.SaveAsPdf(path, pdfsettings);
        }

        [TestMethod]
        public void ExportPdfA2()
        {
            using var p = OpenTemplatePackage("PdfConditionalFormattingTest.xlsx");
            var wb = p.Workbook;
            var pdfsettings = new PdfExportSettings();
            pdfsettings.ArchiveFormat = PdfArchiveFormat.PdfA2b;
            var path = _pdfPath + "ArchivedPdfText.pdf";
            wb.SaveAsPdf(path, pdfsettings);
        }

        private static byte[] Export(PdfExportSettings export)
        {
            using var p = OpenTemplatePackage("PDFTest.xlsx");
            var wb = p.Workbook;
            var settings = GetPdfSettings.BuildBase(wb, wb.Worksheets[wb.View.ActiveTab].PrinterSettings, export);
            settings.ExportTime = FixedExportTime;   // keep output independent of the clock
            using var ms = new MemoryStream();
            new EPPlusToPdfWriter(settings, wb).Save(ms);
            return ms.ToArray();
        }

        private static string AsLatin1(byte[] b) => Encoding.GetEncoding("ISO-8859-1").GetString(b);

        [TestMethod]
        public void PdfA2b_Export_ContainsRequiredStructures()
        {
            var bytes = Export(new PdfExportSettings { ArchiveFormat = PdfArchiveFormat.PdfA2b });
            var s = AsLatin1(bytes);

            // XMP metadata stream with PDF/A identification
            StringAssert.Contains(s, "/Type /Metadata", "Missing XMP metadata stream.");
            StringAssert.Contains(s, "/Subtype /XML", "Metadata stream must be /Subtype /XML.");
            StringAssert.Contains(s, "pdfaid:part>2", "Missing pdfaid:part = 2.");
            StringAssert.Contains(s, "pdfaid:conformance>B", "Missing pdfaid:conformance = B.");

            // Output intent + embedded sRGB ICC profile
            StringAssert.Contains(s, "/Type /OutputIntent", "Missing OutputIntent.");
            StringAssert.Contains(s, "/S /GTS_PDFA1", "OutputIntent subtype must be GTS_PDFA1.");
            StringAssert.Contains(s, "(sRGB IEC61966-2.1)", "Missing sRGB output condition identifier.");
            StringAssert.Contains(s, "/DestOutputProfile", "Missing DestOutputProfile reference.");
            StringAssert.Contains(s, "/OutputIntents [", "Catalog must reference /OutputIntents.");

            // Catalog links the metadata; trailer carries a file identifier
            StringAssert.Contains(s, "/Metadata ", "Catalog must reference /Metadata.");
            StringAssert.Contains(s, "/ID [ <", "Trailer must contain a file identifier array.");

            // Binary marker comment (four bytes >= 0x80) just after the %PDF-1.7 header
            Assert.IsTrue(HasBinaryMarker(bytes), "Missing binary marker comment after the PDF header.");

            // The form-field suppressor is invalid PDF/A and must be forced off
            Assert.IsFalse(s.Contains("/Subtype /Widget"), "Suppressor widget must not be emitted in PDF/A mode.");
            Assert.IsFalse(s.Contains("epplus_noautofield"), "Suppressor field must not be emitted in PDF/A mode.");
        }

        [TestMethod]
        public void PlainPdf_Export_HasNoPdfAStructures()
        {
            // ArchiveFormat defaults to None.
            var s = AsLatin1(Export(new PdfExportSettings()));
            Assert.IsFalse(s.Contains("/Type /Metadata"), "Non-archival export must not contain an XMP metadata stream.");
            Assert.IsFalse(s.Contains("/OutputIntent"), "Non-archival export must not contain an OutputIntent.");
            Assert.IsFalse(s.Contains("/ID [ <"), "Non-archival export must not contain a trailer /ID.");
        }

        // Header is "%PDF-1.7\n" then "%" followed by four bytes >= 0x80.
        private static bool HasBinaryMarker(byte[] b)
        {
            for (int i = 0; i + 4 < b.Length && i < 64; i++)
            {
                if (b[i] == (byte)'%' &&
                    b[i + 1] >= 0x80 && b[i + 2] >= 0x80 && b[i + 3] >= 0x80 && b[i + 4] >= 0x80)
                    return true;
            }
            return false;
        }
    }
}