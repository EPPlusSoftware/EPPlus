/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/09/2026         EPPlus Software AB           Embedding fonts with CFF outlines
 *************************************************************************************************/
using EPPlus.Export.Pdf.Settings;
using EPPlus.Fonts.OpenType;
using OfficeOpenXml;
using OfficeOpenXml.Export.PdfExport;
using OfficeOpenXml.Packaging.Ionic.Zlib;
using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace EPPlus.Export.Pdf.Tests
{
    /// <summary>
    /// A font with CFF outlines (sfnt version 'OTTO') cannot be subset and is embedded whole.
    /// /FontFile2 may only hold a TrueType font program, so the font must be embedded as
    /// /FontFile3 with /Subtype /OpenType, and the descendant CIDFont must be a /CIDFontType0
    /// (CIDToGIDMap only applies to /CIDFontType2 and must not be written).
    /// </summary>
    [TestClass]
    public class CffFontEmbeddingTests : PdfTestBase
    {
        // Latin-1 is a 1:1 byte<->char mapping, so string indices line up with byte offsets.
        private static readonly Encoding Latin1 = Encoding.GetEncoding("ISO-8859-1");

        private const string CffFontFamily = "Source Sans 3";
        private const string TrueTypeFontFamily = "Roboto";

        private static string FontsFolder => Path.Combine(AppContext.BaseDirectory, "Fonts");

        [TestMethod]
        public void Export_CffFont_EmbedsOpenTypeFontFile3WithCIDFontType0()
        {
            var pdf = Latin1.GetString(Export(CffFontFamily, "CffFontEmbedding.pdf"));

            var descriptor = GetFontDescriptor(pdf, "SourceSans3");

            Assert.IsFalse(descriptor.Contains("/FontFile2"), "A CFF font must not be embedded as /FontFile2 (TrueType only).");
            var fontFile = Regex.Match(descriptor, @"/FontFile3\s+(?<num>\d+)\s+0\s+R");
            Assert.IsTrue(fontFile.Success, "The font descriptor of a CFF font must reference a /FontFile3 stream.");

            var streamDict = GetStreamDictionary(pdf, fontFile.Groups["num"].Value);
            Assert.IsTrue(Regex.IsMatch(streamDict, @"/Subtype\s*/OpenType\b"), "The /FontFile3 stream must have /Subtype /OpenType.");

            var fontProgram = GetStreamData(pdf, fontFile.Groups["num"].Value);
            Assert.AreEqual("OTTO", Latin1.GetString(fontProgram, 0, 4), "The embedded OpenType font program must keep sfnt version 'OTTO'.");

            var cidFont = GetCIDFontReferencing(pdf, GetObjectNumber(pdf, descriptor));
            Assert.IsTrue(Regex.IsMatch(cidFont, @"/Subtype\s*/CIDFontType0\b"), "A CIDFont with CFF outlines must be /CIDFontType0.");
            Assert.IsFalse(cidFont.Contains("/CIDToGIDMap"), "/CIDToGIDMap only applies to /CIDFontType2.");
        }

        [TestMethod]
        public void Export_CffFont_EmbedsFontProgramWithoutLayoutTables()
        {
            var pdf = Latin1.GetString(Export(CffFontFamily, null));
            var descriptor = GetFontDescriptor(pdf, "SourceSans3");
            var objectNumber = Regex.Match(descriptor, @"/FontFile3\s+(?<num>\d+)\s+0\s+R").Groups["num"].Value;

            Assert.IsFalse(GetStreamDictionary(pdf, objectNumber).Contains("/Length1"), "/Length1 only applies to Type 1 and TrueType font programs.");

            var embedded = new OpenTypeFont(GetStreamData(pdf, objectNumber));
            CollectionAssert.AreEquivalent(
                new[] { "CFF ", "OS/2", "cmap", "head", "hhea", "hmtx", "maxp", "name", "post" },
                embedded.TableRecords.Keys.ToArray(),
                "The text is already shaped, so the layout tables are not embedded.");
        }

        [TestMethod]
        public void Export_TrueTypeFont_StillEmbedsFontFile2WithCIDFontType2()
        {
            var pdf = Latin1.GetString(Export(TrueTypeFontFamily, null));

            var descriptor = GetFontDescriptor(pdf, "Roboto");

            Assert.IsTrue(Regex.IsMatch(descriptor, @"/FontFile2\s+\d+\s+0\s+R"), "A TrueType font must be embedded as /FontFile2.");
            Assert.IsFalse(descriptor.Contains("/FontFile3"));

            var cidFont = GetCIDFontReferencing(pdf, GetObjectNumber(pdf, descriptor));
            Assert.IsTrue(Regex.IsMatch(cidFont, @"/Subtype\s*/CIDFontType2\b"));
            StringAssert.Contains(cidFont, "/CIDToGIDMap /Identity");
        }

        private byte[] Export(string fontFamily, string pdfFileName)
        {
            using (var package = OpenPackage("CffFontEmbedding.xlsx", true))
            {
                package.Workbook.ConfigureFonts(x =>
                {
                    x.SearchSystemDirectories = false;
                    x.FontDirectories.Add(FontsFolder);
                });
                var sheet = package.Workbook.Worksheets.Add("Cff");
                sheet.Cells["A1"].Value = "Hello CFF";
                sheet.Cells["A1"].Style.Font.Name = fontFamily;
                sheet.Cells["A1"].Style.Font.Size = 24;

                var settings = new PdfRenderSettings(package.Workbook.RenderContext.FontEngine);
                byte[] bytes;
                using (var stream = new MemoryStream())
                {
                    new EPPlusToPdfWriter(settings, sheet).Save(stream);
                    bytes = stream.ToArray();
                }

                // Written out for inspection with an external validator when the output folder exists.
                if (pdfFileName != null && Directory.Exists(_pdfPath))
                {
                    File.WriteAllBytes(Path.Combine(_pdfPath, pdfFileName), bytes);
                }
                return bytes;
            }
        }

        // The objects EPPlus writes are "N 0 obj\n...\nendobj" with no object streams.
        private static MatchCollection Objects(string pdf)
        {
            return Regex.Matches(pdf, @"(?<![0-9])(?<num>\d+)\s+0\s+obj\s*(?<body>.*?)\bendobj", RegexOptions.Singleline);
        }

        private static string GetFontDescriptor(string pdf, string fontNamePart)
        {
            foreach (Match m in Objects(pdf))
            {
                var body = m.Groups["body"].Value;
                if (body.Contains("/Type /FontDescriptor") && Regex.IsMatch(body, @"/FontName\s*/[^\s/]*" + fontNamePart))
                    return m.Value;
            }
            Assert.Fail("No font descriptor for " + fontNamePart + " was found in the PDF.");
            return null;
        }

        private static string GetObjectNumber(string pdf, string objectText)
        {
            return Regex.Match(objectText, @"^(?<num>\d+)\s+0\s+obj").Groups["num"].Value;
        }

        private static string GetCIDFontReferencing(string pdf, string descriptorObjectNumber)
        {
            foreach (Match m in Objects(pdf))
            {
                var body = m.Groups["body"].Value;
                if (Regex.IsMatch(body, @"/Subtype\s*/CIDFontType[02]\b") &&
                    Regex.IsMatch(body, @"/FontDescriptor\s+" + descriptorObjectNumber + @"\s+0\s+R"))
                    return body;
            }
            Assert.Fail("No CIDFont references font descriptor " + descriptorObjectNumber + ".");
            return null;
        }

        private static Match GetStreamObject(string pdf, string objectNumber)
        {
            var m = Regex.Match(pdf, @"(?<![0-9])" + objectNumber + @"\s+0\s+obj\s*(?<dict><<.*?>>)\s*stream\r?\n", RegexOptions.Singleline);
            Assert.IsTrue(m.Success, "Object " + objectNumber + " is not a stream.");
            return m;
        }

        private static string GetStreamDictionary(string pdf, string objectNumber)
        {
            return GetStreamObject(pdf, objectNumber).Groups["dict"].Value;
        }

        private static byte[] GetStreamData(string pdf, string objectNumber)
        {
            var m = GetStreamObject(pdf, objectNumber);
            int start = m.Index + m.Length;
            var length = Regex.Match(m.Groups["dict"].Value, @"/Length\s+(?<len>\d+)");
            Assert.IsTrue(length.Success, "The stream has no direct /Length.");
            var raw = Latin1.GetBytes(pdf.Substring(start, int.Parse(length.Groups["len"].Value)));
            if (!m.Groups["dict"].Value.Contains("/FlateDecode"))
                return raw;
            using (var input = new MemoryStream(raw))
            using (var zlib = new ZlibStream(input, CompressionMode.Decompress))
            using (var output = new MemoryStream())
            {
                zlib.CopyTo(output);
                return output.ToArray();
            }
        }
    }
}
