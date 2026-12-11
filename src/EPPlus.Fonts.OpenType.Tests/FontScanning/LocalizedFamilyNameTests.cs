/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/10/2026         EPPlus Software AB           Localized family names (CJK Excel font names)
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Scanner;
using EPPlus.Fonts.OpenType.Tables.Name;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml.Interfaces.Fonts;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tests.FontScanning
{
    /// <summary>
    /// CJK versions of Excel write font names in the local language ("游ゴシック",
    /// "ＭＳ Ｐゴシック", "맑은 고딕"). The scanner indexes the localized family names in each
    /// font's name table so these resolve to the installed font. The tests against installed
    /// fonts are Inconclusive when the font is missing.
    /// </summary>
    [TestClass]
    public class LocalizedFamilyNameTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        // -----------------------------------------------------------------------------------------
        // NameTable.GetLocalizedFamilyNames — no installed fonts needed
        // -----------------------------------------------------------------------------------------

        private static NameRecord Record(ushort platformId, ushort languageId, NameRecordTypes type, string name)
        {
            return new NameRecord
            {
                platformId = platformId,
                encodingId = 1,
                languageID = languageId,
                nameId = (ushort)type,
                RecordType = type,
                Name = name,
            };
        }

        [TestMethod]
        public void GetLocalizedFamilyNames_ReturnsOtherNameId1Names()
        {
            var table = new NameTable
            {
                NameRecords = new[]
                {
                    Record(3, 0x0409, NameRecordTypes.FontFamilyName, "Yu Gothic"),
                    Record(3, 0x0411, NameRecordTypes.FontFamilyName, "游ゴシック"),
                    Record(0, 0, NameRecordTypes.FontFamilyName, "游ゴシック"), // duplicate
                }
            };

            CollectionAssert.AreEqual(new[] { "游ゴシック" }, table.GetLocalizedFamilyNames("Yu Gothic"));
        }

        [TestMethod]
        public void GetLocalizedFamilyNames_IgnoresTypographicFamilyWhenNameId1Exists()
        {
            // Yu Gothic Light: nameID 16 is "Yu Gothic"/"游ゴシック", which must not make the Light face
            // answer to a request for 游ゴシック.
            var table = new NameTable
            {
                NameRecords = new[]
                {
                    Record(3, 0x0409, NameRecordTypes.FontFamilyName, "Yu Gothic Light"),
                    Record(3, 0x0409, NameRecordTypes.TypographicFamilyName, "Yu Gothic"),
                    Record(3, 0x0411, NameRecordTypes.FontFamilyName, "游ゴシック Light"),
                    Record(3, 0x0411, NameRecordTypes.TypographicFamilyName, "游ゴシック"),
                }
            };

            CollectionAssert.AreEqual(new[] { "游ゴシック Light" }, table.GetLocalizedFamilyNames("Yu Gothic Light"));
        }

        [TestMethod]
        public void GetLocalizedFamilyNames_UsesTypographicFamilyWhenNameId1IsMissing()
        {
            var table = new NameTable
            {
                NameRecords = new[]
                {
                    Record(3, 0x0409, NameRecordTypes.TypographicFamilyName, "Example Sans"),
                    Record(3, 0x0411, NameRecordTypes.TypographicFamilyName, "例サンス"),
                }
            };

            CollectionAssert.AreEqual(new[] { "例サンス" }, table.GetLocalizedFamilyNames("Example Sans"));
        }

        [TestMethod]
        public void GetLocalizedFamilyNames_IgnoresMacintoshRecordsAndReturnsNullWhenNone()
        {
            // Macintosh records use legacy encodings (Shift-JIS, Big5, ...) that may not decode.
            var table = new NameTable
            {
                NameRecords = new[]
                {
                    Record(3, 0x0409, NameRecordTypes.FontFamilyName, "Arial"),
                    Record(1, 11, NameRecordTypes.FontFamilyName, "garbled"),
                    Record(3, 0x0407, NameRecordTypes.FontFamilyName, "ARIAL"), // same name, other case
                }
            };

            Assert.IsNull(table.GetLocalizedFamilyNames("Arial"));
        }

        // -----------------------------------------------------------------------------------------
        // Installed fonts (Windows)
        // -----------------------------------------------------------------------------------------

        [DataTestMethod]
        [DataRow("游ゴシック", "Yu Gothic", FontSubFamily.Regular)]
        [DataRow("游ゴシック", "Yu Gothic", FontSubFamily.Bold)]
        [DataRow("游ゴシック Light", "Yu Gothic Light", FontSubFamily.Regular)]
        [DataRow("ＭＳ Ｐゴシック", "MS PGothic", FontSubFamily.Regular)]
        [DataRow("ＭＳ ゴシック", "MS Gothic", FontSubFamily.Regular)]
        [DataRow("宋体", "SimSun", FontSubFamily.Regular)]
        [DataRow("微软雅黑", "Microsoft YaHei", FontSubFamily.Regular)]
        [DataRow("맑은 고딕", "Malgun Gothic", FontSubFamily.Regular)]
        public void FindBestMatch_LocalizedName_ReturnsInstalledFamily(string localizedName, string familyName, FontSubFamily style)
        {
            RequireFont(SystemFontsEngine, familyName, style);

            var face = FontScannerV2.FindBestMatch(string.Empty, localizedName, style, true);

            Assert.IsNotNull(face);
            Assert.AreEqual(familyName, face.FamilyName);
            Assert.AreEqual(style, face.Subfamily);
            Assert.IsTrue(face.IsExactMatch, "IsExactMatch was false");
            Assert.AreEqual(localizedName, face.MatchedLocalizedFamilyName);
        }

        [TestMethod]
        public void FindBestMatch_EnglishName_IsNotMarkedAsLocalizedMatch()
        {
            RequireFont(SystemFontsEngine, "Yu Gothic", FontSubFamily.Regular);

            var face = FontScannerV2.FindBestMatch(string.Empty, "Yu Gothic", FontSubFamily.Regular, true);

            Assert.AreEqual("Yu Gothic", face.FamilyName);
            Assert.IsTrue(face.IsExactMatch);
            Assert.IsNull(face.MatchedLocalizedFamilyName);
        }

        [TestMethod]
        public void FindBestMatch_PartOfLocalizedName_DoesNotMatch()
        {
            // Localized names are matched as whole names only, never as substrings.
            RequireFont(SystemFontsEngine, "Yu Gothic", FontSubFamily.Regular);

            var face = FontScannerV2.FindBestMatch(string.Empty, "ゴシック", FontSubFamily.Regular, true);

            Assert.IsTrue(face == null || face.MatchedLocalizedFamilyName == null || !face.IsExactMatch,
                "A part of a localized name must not give an exact match.");
        }

        [TestMethod]
        public void Engine_LocalizedName_ResolvesWithoutConfigurationAndLogsIt()
        {
            RequireFont(SystemFontsEngine, "Yu Gothic", FontSubFamily.Regular);

            var log = new CollectingFontLogger();
            using (var engine = new OpenTypeFontEngine(c => c.Logger = log))
            {
                Assert.AreEqual(FontAvailability.Exact, engine.GetFontAvailability("游ゴシック", FontSubFamily.Regular));
                Assert.IsNotNull(engine.GetTextShaper("游ゴシック"));
            }

            Assert.AreEqual(0, log.GetEvents(FontLogEventType.FontLastResort).Count, "游ゴシック fell back to the last-resort font.");
            Assert.AreEqual(0, log.GetEvents(FontLogEventType.FontFallback).Count, "游ゴシック was resolved through a fallback chain.");
            var resolved = log.GetEvents(FontLogEventType.FontResolved).Where(e => e.RequestedFont == "游ゴシック").ToList();
            Assert.AreEqual(1, resolved.Count);
            Assert.AreEqual("Yu Gothic", resolved[0].ResolvedFont);
        }
    }
}
