/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  27/11/2025         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using EPPlus.Export.Pdf.Tests;
using OfficeOpenXml.Export.PdfExport;
using OfficeOpenXml.Export.PdfExport.Settings;
using System.Text;

namespace EPPlusTest.PDF
{
    [TestClass]
    public class PdfArchiveFormatTests : PdfTestBase
    {
        private static readonly DateTime FixedExportTime = new DateTime(2026, 1, 2, 3, 4, 5);

        //SAVE PDF FILES TESTS

        [TestMethod]
        public void ExportPdfA2a()
        {
            using var p = OpenTemplatePackage("PDFTest.xlsx");
            var wb = p.Workbook;
            var pdfsettings = new PdfExportSettings
            {
                ArchiveFormat = PdfArchiveFormat.PdfA2a,
                Language = "sv-SE"
            };
            var path = _pdfPath + "ArchivedPdfA2a.pdf";
            wb.SaveAsPdf(path, pdfsettings);
        }

        [TestMethod]
        public void ExportPdfA3a()
        {
            using var p = OpenTemplatePackage("PDFTest.xlsx");
            var wb = p.Workbook;
            var pdfsettings = new PdfExportSettings
            {
                ArchiveFormat = PdfArchiveFormat.PdfA3a
            };
            var path = _pdfPath + "ArchivedPdfA3a.pdf";
            wb.SaveAsPdf(path, pdfsettings);
        }

        [TestMethod]
        public void ExportPdfA2b()
        {
            using var p = OpenTemplatePackage("PDFTest.xlsx");
            var wb = p.Workbook;
            var pdfsettings = new PdfExportSettings
            {
                ArchiveFormat = PdfArchiveFormat.PdfA2b
            };
            var path = _pdfPath + "ArchivedPdfA2b.pdf";
            wb.SaveAsPdf(path, pdfsettings);
        }

        [TestMethod]
        public void ExportPdfA3b()
        {
            using var p = OpenTemplatePackage("PDFTest.xlsx");
            var wb = p.Workbook;
            var pdfsettings = new PdfExportSettings
            {
                ArchiveFormat = PdfArchiveFormat.PdfA3b
            };
            var path = _pdfPath + "ArchivedPdfA3b.pdf";
            wb.SaveAsPdf(path, pdfsettings);
        }

        [TestMethod]
        public void ExportPdfA2u()
        {
            using var p = OpenTemplatePackage("PDFTest.xlsx");
            var wb = p.Workbook;
            var pdfsettings = new PdfExportSettings
            {
                ArchiveFormat = PdfArchiveFormat.PdfA2u
            };
            var path = _pdfPath + "ArchivedPdfA2u.pdf";
            wb.SaveAsPdf(path, pdfsettings);
        }

        [TestMethod]
        public void ExportPdfA3u()
        {
            using var p = OpenTemplatePackage("PDFTest.xlsx");
            var wb = p.Workbook;
            var pdfsettings = new PdfExportSettings
            {
                ArchiveFormat = PdfArchiveFormat.PdfA3u
            };
            var path = _pdfPath + "ArchivedPdfA3u.pdf";
            wb.SaveAsPdf(path, pdfsettings);
        }


        //VERIFY TESTS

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
            Assert.IsFalse(s.Contains("/StructTreeRoot"), "Non-archival export must not contain a structure tree.");
            Assert.IsFalse(s.Contains("/MarkInfo"), "Non-archival export must not be marked as tagged.");
            Assert.IsFalse(s.Contains("/Lang ("), "Non-archival export must not emit /Lang.");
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

        [TestMethod]
        public void PdfA3b_Export_HasPart3Identification()
        {
            var s = AsLatin1(Export(new PdfExportSettings { ArchiveFormat = PdfArchiveFormat.PdfA3b }));
            StringAssert.Contains(s, "pdfaid:part>3", "PDF/A-3b must declare pdfaid:part = 3.");
            StringAssert.Contains(s, "pdfaid:conformance>B", "PDF/A-3b must declare conformance = B.");
            // Everything else is identical to 2b, so the structural checks already cover it.
            StringAssert.Contains(s, "/S /GTS_PDFA1", "OutputIntent must still be present for 3b.");
        }

        [TestMethod]
        public void PdfA2a_Export_IsTaggedWithStructureTree()
        {
            var s = AsLatin1(Export(new PdfExportSettings { ArchiveFormat = PdfArchiveFormat.PdfA2a }));

            StringAssert.Contains(s, "pdfaid:part>2", "PDF/A-2a must declare pdfaid:part = 2.");
            StringAssert.Contains(s, "pdfaid:conformance>A", "PDF/A-2a must declare conformance = A.");

            // Catalog wiring for a tagged document
            StringAssert.Contains(s, "/StructTreeRoot ", "Catalog must reference the structure tree root.");
            StringAssert.Contains(s, "/MarkInfo << /Marked true >>", "Catalog must mark the document as tagged.");

            // No user language supplied -> en-US default at level A
            StringAssert.Contains(s, "/Lang (en-US)", "Level A must emit a default /Lang of en-US.");

            // Output intent is still required at level A
            StringAssert.Contains(s, "/S /GTS_PDFA1", "OutputIntent must still be present at level A.");
        }

        [TestMethod]
        public void PdfA2a_Export_UsesUserLanguage()
        {
            var s = AsLatin1(Export(new PdfExportSettings
            {
                ArchiveFormat = PdfArchiveFormat.PdfA2a,
                Language = "sv-SE"
            }));
            StringAssert.Contains(s, "/Lang (sv-SE)", "User-supplied language must win over the en-US default.");
            Assert.IsFalse(s.Contains("/Lang (en-US)"), "Default language must not also be emitted.");
        }

        [TestMethod]
        public void PdfA3a_Export_HasPart3TaggedIdentification()
        {
            var s = AsLatin1(Export(new PdfExportSettings { ArchiveFormat = PdfArchiveFormat.PdfA3a }));
            StringAssert.Contains(s, "pdfaid:part>3", "PDF/A-3a must declare pdfaid:part = 3.");
            StringAssert.Contains(s, "pdfaid:conformance>A", "PDF/A-3a must declare conformance = A.");
            StringAssert.Contains(s, "/StructTreeRoot ", "PDF/A-3a must be tagged.");
        }

        [TestMethod]
        public void PdfA2u_Export_HasUnicodeConformance()
        {
            var s = AsLatin1(Export(new PdfExportSettings { ArchiveFormat = PdfArchiveFormat.PdfA2u }));
            StringAssert.Contains(s, "pdfaid:part>2", "PDF/A-2u must declare pdfaid:part = 2.");
            StringAssert.Contains(s, "pdfaid:conformance>U", "PDF/A-2u must declare conformance = U.");
            StringAssert.Contains(s, "/ToUnicode ", "Embedded font must carry a ToUnicode CMap.");
            Assert.IsFalse(s.Contains("/StructTreeRoot"), "Level U is not tagged and must have no structure tree.");
        }
    }
}