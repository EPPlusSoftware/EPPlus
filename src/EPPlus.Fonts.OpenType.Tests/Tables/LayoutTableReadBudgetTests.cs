/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Tests for the GSUB/GPOS read budget
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tests.Helpers;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml.Interfaces.Fonts;
using System;
using System.IO;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tests.Tables
{
    /// <summary>
    /// Tests that a GPOS table whose offsets make the parser read the same data over and over
    /// is stopped by the read budget, ignored, and reported as a warning via IFontLogger.
    /// The malformed font is Roboto-Regular.ttf with its GPOS table contents replaced.
    /// </summary>
    [TestClass]
    public class LayoutTableReadBudgetTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private const int SubtableCount = 2000;
        private const int CoverageGlyphCount = 4000;

        private static void WriteUInt16(byte[] b, int pos, int v)
        {
            b[pos] = (byte)(v >> 8);
            b[pos + 1] = (byte)v;
        }

        private static byte[] LoadRoboto()
        {
            return File.ReadAllBytes(Path.Combine(FontFolder, "Roboto-Regular.ttf"));
        }

        /// <summary>
        /// Replaces the GPOS table contents with: one SinglePos lookup with 2000 subtable offsets
        /// that all point to the same subtable, whose coverage table lists 4000 glyphs. About 12 KB
        /// of data that the parser would read 2000 times (about 16 MB).
        /// </summary>
        private static byte[] BuildFontWithAmplifyingGpos()
        {
            var bytes = LoadRoboto();
            FontTestHelper.FindTableInDirectory(bytes, "GPOS", out int gpos, out int gposLength);

            int lookupList = 10;
            int lookup = lookupList + 4;
            int subtable = lookup + 6 + 2 * SubtableCount;
            int coverage = subtable + 8;
            int end = coverage + 4 + 2 * CoverageGlyphCount;
            Assert.IsTrue(end <= gposLength, "The crafted GPOS must fit in Roboto's GPOS table.");

            Array.Clear(bytes, gpos, gposLength);

            // GPOS header: version 1.0, no ScriptList or FeatureList, LookupList at 10
            WriteUInt16(bytes, gpos + 0, 1);
            WriteUInt16(bytes, gpos + 2, 0);
            WriteUInt16(bytes, gpos + 8, lookupList);

            // LookupList: one lookup
            WriteUInt16(bytes, gpos + lookupList, 1);
            WriteUInt16(bytes, gpos + lookupList + 2, lookup - lookupList);

            // Lookup: type 1 (SinglePos), every subtable offset points to the same subtable
            WriteUInt16(bytes, gpos + lookup, 1);
            WriteUInt16(bytes, gpos + lookup + 4, SubtableCount);
            for (int i = 0; i < SubtableCount; i++)
                WriteUInt16(bytes, gpos + lookup + 6 + 2 * i, subtable - lookup);

            // SinglePos format 1: coverage at +8, ValueFormat XAdvance, value 10
            WriteUInt16(bytes, gpos + subtable, 1);
            WriteUInt16(bytes, gpos + subtable + 2, coverage - subtable);
            WriteUInt16(bytes, gpos + subtable + 4, 0x0004);
            WriteUInt16(bytes, gpos + subtable + 6, 10);

            // Coverage format 1 with glyphs 0..3999
            WriteUInt16(bytes, gpos + coverage, 1);
            WriteUInt16(bytes, gpos + coverage + 2, CoverageGlyphCount);
            for (int g = 0; g < CoverageGlyphCount; g++)
                WriteUInt16(bytes, gpos + coverage + 4 + 2 * g, g);

            return bytes;
        }

        [TestMethod]
        [Timeout(5000)]
        public void Load_AmplifyingGpos_TableIgnoredWithWarning()
        {
            var font = new OpenTypeFont(BuildFontWithAmplifyingGpos());

            Assert.IsNull(font.GposTable);
            Assert.IsNotNull(font.GsubTable, "GSUB is not affected and must still load.");

            var warnings = font.LoadWarnings;
            Assert.AreEqual(1, warnings.Length);
            StringAssert.Contains(warnings[0], "GPOS");
        }

        [TestMethod]
        [Timeout(5000)]
        public void GetFromBytes_AmplifyingGpos_LogsFontTableIgnoredWarning()
        {
            var log = new CollectingFontLogger();
            var engine = new OpenTypeFontEngine(c =>
            {
                c.SearchSystemDirectories = false;
                c.Logger = log;
            });

            var font = engine.GetFromBytes(BuildFontWithAmplifyingGpos());

            Assert.IsNull(font.GposTable);
            var events = log.GetEvents(FontLogEventType.FontTableIgnored);
            Assert.AreEqual(1, events.Count);
            Assert.AreEqual(FontLogSeverity.Warning, events[0].Severity);
            StringAssert.Contains(events[0].Message, "GPOS");
        }

        [TestMethod]
        [Timeout(5000)]
        public void GetFromBytes_ValidFont_NoWarningsAndTablesLoaded()
        {
            var log = new CollectingFontLogger();
            var engine = new OpenTypeFontEngine(c =>
            {
                c.SearchSystemDirectories = false;
                c.Logger = log;
            });

            var font = engine.GetFromBytes(LoadRoboto());

            Assert.IsNotNull(font.GsubTable);
            Assert.IsNotNull(font.GposTable);
            Assert.AreEqual(0, font.LoadWarnings.Length);
            Assert.AreEqual(0, log.GetEvents(FontLogEventType.FontTableIgnored).Count);
        }
    }
}
