/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Tests for the shaping subtable reference limit
  12/03/2026         EPPlus Software AB           Assert the limit instead of the time taken
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.TextShaping;
using EPPlus.Fonts.OpenType.TextShaping.Contextual;
using EPPlus.Fonts.OpenType.TextShaping.Kerning;
using EPPlus.Fonts.OpenType.TextShaping.Ligatures;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.IO;
using System.Linq;
using System.Text;

namespace EPPlus.Fonts.OpenType.Tests.TextShaping
{
    /// <summary>
    /// Tests that a font whose feature lists the same lookup many times, with a lookup that has many
    /// offsets to the same subtable, cannot make building and using a TextShaper grow with the square
    /// of the table size: the processors stop collecting at ShapingLimits.MaxSubtableReferences.
    /// The fonts are Roboto-Regular.ttf with a crafted GPOS or GSUB table appended to the end of the file.
    /// </summary>
    [TestClass]
    public class ShapingLookupReferenceLimitTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        // 300 lookup references x 300 subtable offsets = 90000 subtable references, more than
        // ShapingLimits.MaxSubtableReferences. Kept small so the tests stay fast; a malformed
        // font can repeat far more, and without the limit the work grows with the square.
        private const int RepeatCount = 300;

        private static void WriteUInt16(byte[] b, int pos, int v)
        {
            b[pos] = (byte)(v >> 8);
            b[pos + 1] = (byte)v;
        }

        private static void WriteUInt32(byte[] b, int pos, uint v)
        {
            b[pos] = (byte)(v >> 24);
            b[pos + 1] = (byte)(v >> 16);
            b[pos + 2] = (byte)(v >> 8);
            b[pos + 3] = (byte)v;
        }

        /// <summary>
        /// Returns Roboto whose <paramref name="tableTag"/> table is replaced by one feature
        /// <paramref name="featureTag"/> that lists lookup 0 <paramref name="n"/> times, where lookup 0
        /// (of <paramref name="lookupType"/>) has <paramref name="n"/> offsets to the same subtable.
        /// <paramref name="subtableHeader"/> is the subtable. If <paramref name="hasCoverage"/> is true,
        /// its coverage offset (bytes 2-3) is filled in and points to an empty coverage table after it.
        /// </summary>
        private static byte[] BuildFont(string tableTag, string featureTag, int lookupType, int[] subtableHeader, bool hasCoverage, int n)
        {
            var font = File.ReadAllBytes(Path.Combine(FontFolder, "Roboto-Regular.ttf"));
            int table = (font.Length + 3) & ~3;
            const int featureList = 10;
            int feature = featureList + 8;
            int lookupList = feature + 4 + 2 * n;
            int lookup = lookupList + 4;
            int subtable = lookup + 6 + 2 * n;
            int coverage = subtable + 2 * subtableHeader.Length;
            int length = hasCoverage ? coverage + 4 : coverage;
            Assert.IsTrue(lookupList <= ushort.MaxValue && subtable - lookup <= ushort.MaxValue);

            var bytes = new byte[table + length];
            Array.Copy(font, bytes, font.Length);
            int record = GsubTestFontBuilder.RecordPosition(bytes, tableTag);
            WriteUInt32(bytes, record + 8, (uint)table);
            WriteUInt32(bytes, record + 12, (uint)length);

            // Header: version 1.0, no ScriptList, FeatureList and LookupList
            WriteUInt16(bytes, table, 1);
            WriteUInt16(bytes, table + 6, featureList);
            WriteUInt16(bytes, table + 8, lookupList);
            // FeatureList: one feature record
            WriteUInt16(bytes, table + featureList, 1);
            Encoding.ASCII.GetBytes(featureTag).CopyTo(bytes, table + featureList + 2);
            WriteUInt16(bytes, table + featureList + 6, feature - featureList);
            // Feature: n lookup indices, all 0
            WriteUInt16(bytes, table + feature + 2, n);
            // LookupList: one lookup
            WriteUInt16(bytes, table + lookupList, 1);
            WriteUInt16(bytes, table + lookupList + 2, lookup - lookupList);
            // Lookup: n offsets to the same subtable
            WriteUInt16(bytes, table + lookup, lookupType);
            WriteUInt16(bytes, table + lookup + 4, n);
            for (int i = 0; i < n; i++)
                WriteUInt16(bytes, table + lookup + 6 + 2 * i, subtable - lookup);
            // Subtable, optionally with its coverage offset pointing to an empty format 1 coverage
            for (int i = 0; i < subtableHeader.Length; i++)
                WriteUInt16(bytes, table + subtable + 2 * i, subtableHeader[i]);
            if (hasCoverage)
            {
                WriteUInt16(bytes, table + subtable + 2, coverage - subtable);
                WriteUInt16(bytes, table + coverage, 1);
            }
            return bytes;
        }

        // Lookups whose subtables are all collected (ligature and contextual lookups) count as
        // RepeatCount references each, so only this many fit within the limit.
        private const int WholeLookupsWithinLimit = ShapingLimits.MaxSubtableReferences / RepeatCount;

        [TestMethod]
        public void GposKerning_RepeatedLookupReferences_StopsAtSubtableReferenceLimit()
        {
            // PairPos format 1: format, coverage offset, ValueFormat1 (XAdvance), ValueFormat2, PairSetCount 0
            var font = new OpenTypeFont(BuildFont("GPOS", "kern", 2, new[] { 1, 0, 4, 0, 0 }, true, RepeatCount));

            var subtables = GposKerningProvider.FindAllKerningSubtables(font.GposTable);

            Assert.AreEqual(ShapingLimits.MaxSubtableReferences, subtables.Count);
            Assert.AreEqual(4, new TextShaper(TestFolderEngine, font).Shape("AVAV").Glyphs.Length);
        }

        [TestMethod]
        public void Ligatures_RepeatedLookupReferences_StopsAtSubtableReferenceLimit()
        {
            // LigatureSubst format 1: format, coverage offset, LigatureSetCount 0
            var font = new OpenTypeFont(BuildFont("GSUB", "liga", 4, new[] { 1, 0, 0 }, true, RepeatCount));

            var lookups = LigatureProcessor.BuildLookupsByFeatureTag(font.GsubTable);

            Assert.AreEqual(WholeLookupsWithinLimit, lookups["liga"].Count);
            Assert.AreEqual(6, new TextShaper(TestFolderEngine, font).Shape("office").Glyphs.Length);
        }

        [TestMethod]
        public void ContextualSubstitution_RepeatedLookupReferences_StopsAtSubtableReferenceLimit()
        {
            // ChainContextSubst format 3 with no glyph sequences: format, backtrack count 0, input count 0,
            // lookahead count 0, substitution count 0.
            var font = new OpenTypeFont(BuildFont("GSUB", "calt", 6, new[] { 3, 0, 0, 0, 0 }, false, RepeatCount));

            var lookups = ChainingContextualProcessor.FindContextualLookupsForFeature(font.GsubTable, "calt", null, null);

            Assert.AreEqual(WholeLookupsWithinLimit, lookups.Count);
            Assert.AreEqual(4, new TextShaper(TestFolderEngine, font).Shape("text").Glyphs.Length);
        }
    }
}
