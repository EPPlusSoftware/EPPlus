/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/03/2026         EPPlus Software AB           Tests for the work of rewriting GSUB and GPOS subtables
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Subsetting;
using EPPlus.Fonts.OpenType.Tests.Helpers;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.IO;
using System.Linq;
using System.Text;

namespace EPPlus.Fonts.OpenType.Tests.Subsetting
{
    /// <summary>
    /// Tests that rewriting a GSUB or GPOS subtable for a subset does work in proportion to the
    /// subset size, not to the 65535 possible glyph IDs or to everything the coverage lists, and that a
    /// malformed font that references the same subtable many times is stopped at
    /// FontSubsettingContext.MaxLayoutSubsetWork. The fonts are Roboto-Regular.ttf with a crafted GSUB
    /// or GPOS table appended to the end of the file: one lookup with <see cref="References"/> offsets
    /// to the same subtable, whose coverage lists every glyph ID.
    /// </summary>
    [TestClass]
    public class LayoutRewriteLimitTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private const int References = 1000;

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
        /// Returns Roboto whose <paramref name="tableTag"/> table has one feature
        /// <paramref name="featureTag"/> with one lookup of <paramref name="lookupType"/>, which has
        /// <see cref="References"/> offsets to one subtable. <paramref name="subtable"/> is the
        /// subtable without its coverage; its coverage offset (bytes 2-3) is filled in and points to a
        /// format 2 coverage of glyphs 0-65534 written after it.
        /// </summary>
        private static OpenTypeFont BuildFont(string tableTag, string featureTag, int lookupType, int[] subtable)
        {
            var font = File.ReadAllBytes(Path.Combine(FontFolder, "Roboto-Regular.ttf"));
            int table = (font.Length + 3) & ~3;
            const int featureList = 10;
            const int feature = featureList + 8;
            const int lookupList = feature + 6;
            const int lookup = lookupList + 4;
            int sub = lookup + 6 + 2 * References;
            int coverage = sub + 2 * subtable.Length;
            int length = coverage + 10;

            var bytes = new byte[table + length];
            Array.Copy(font, bytes, font.Length);
            int record = GsubTestFontBuilder.RecordPosition(bytes, tableTag);
            WriteUInt32(bytes, record + 8, (uint)table);
            WriteUInt32(bytes, record + 12, (uint)length);

            // Header: version 1.0, no ScriptList, FeatureList and LookupList
            WriteUInt16(bytes, table, 1);
            WriteUInt16(bytes, table + 6, featureList);
            WriteUInt16(bytes, table + 8, lookupList);
            // FeatureList: one feature that uses lookup 0
            WriteUInt16(bytes, table + featureList, 1);
            Encoding.ASCII.GetBytes(featureTag).CopyTo(bytes, table + featureList + 2);
            WriteUInt16(bytes, table + featureList + 6, feature - featureList);
            WriteUInt16(bytes, table + feature + 2, 1);
            // LookupList: one lookup with References offsets to the same subtable
            WriteUInt16(bytes, table + lookupList, 1);
            WriteUInt16(bytes, table + lookupList + 2, lookup - lookupList);
            WriteUInt16(bytes, table + lookup, lookupType);
            WriteUInt16(bytes, table + lookup + 4, References);
            for (int i = 0; i < References; i++)
                WriteUInt16(bytes, table + lookup + 6 + 2 * i, sub - lookup);
            // The subtable and its coverage: one range 0-65534
            for (int i = 0; i < subtable.Length; i++)
                WriteUInt16(bytes, table + sub + 2 * i, subtable[i]);
            WriteUInt16(bytes, table + sub + 2, coverage - sub);
            WriteUInt16(bytes, table + coverage, 2);
            WriteUInt16(bytes, table + coverage + 2, 1);
            WriteUInt16(bytes, table + coverage + 4, 0);
            WriteUInt16(bytes, table + coverage + 6, 65534);
            WriteUInt16(bytes, table + coverage + 8, 0);
            return new OpenTypeFont(bytes);
        }

        // SinglePos format 1: format, coverage offset, ValueFormat (XAdvance), XAdvance -5
        private static OpenTypeFont SharedSinglePosFont()
        {
            return BuildFont("GPOS", "kern", 1, new[] { 1, 0, 4, -5 });
        }

        // SingleSubst format 1: format, coverage offset, delta 0 (every glyph substitutes itself)
        private static OpenTypeFont SharedSingleSubstFont()
        {
            return BuildFont("GSUB", "liga", 1, new[] { 1, 0, 0 });
        }

        /// <summary>
        /// Runs the layout steps of subsetting for the subset of .notdef and 'a' and returns the
        /// context, to read the work counted.
        /// </summary>
        private static FontSubsettingContext RewriteLayoutTables(OpenTypeFont font)
        {
            var context = new FontSubsettingContext(font, new[] { (int)'a' });
            Assert.IsTrue(font.CmapTable.TryGetGlyphId('a', out ushort a));
            foreach (ushort glyph in new ushort[] { 0, a })
            {
                context.IncludedGlyphs.Add(glyph);
                context.OldToNewGlyphId[glyph] = (ushort)context.NewToOldGlyphId.Count;
                context.NewToOldGlyphId.Add(glyph);
            }
            new GsubSubsetProcessor().Rewrite(context);
            new GposSubsetProcessor().Rewrite(context);
            return context;
        }

        [TestMethod]
        public void Rewrite_SharedSinglePosSubtable_WorkGrowsWithSubsetSize()
        {
            var context = RewriteLayoutTables(SharedSinglePosFont());

            int subsetSize = context.NewToOldGlyphId.Count;
            Assert.IsTrue(context.LayoutSubsetWork <= References * (subsetSize + 1),
                "Rewrite work " + context.LayoutSubsetWork + " for " + References + " references and " + subsetSize + " glyphs.");
            Assert.AreEqual(References, context.SubsetFont.GposTable.LookupList.Lookups.Single().SubTables.Count);
        }

        [TestMethod]
        public void Rewrite_SharedSingleSubstSubtable_WorkGrowsWithSubsetSize()
        {
            var context = RewriteLayoutTables(SharedSingleSubstFont());

            int subsetSize = context.NewToOldGlyphId.Count;
            Assert.IsTrue(context.LayoutSubsetWork <= References * (subsetSize + 1),
                "Rewrite work " + context.LayoutSubsetWork + " for " + References + " references and " + subsetSize + " glyphs.");
            Assert.AreEqual(References, context.SubsetFont.GsubTable.LookupList.Lookups.Single().SubTables.Count);
        }

        [TestMethod]
        public void CreateSubset_SharedSubtableBeyondLimit_StopsAndStaysValid()
        {
            const long limit = 500;
            var font = SharedSinglePosFont();

            var subset = font.CreateSubset("a".ToCharArray(), new SubsetOptions { MaxLayoutSubsetWork = limit });
            var reparsed = new OpenTypeFont(subset.Serialize());

            Assert.IsTrue(reparsed.CmapTable.TryGetGlyphId('a', out _));
            int subtables = reparsed.GposTable?.LookupList?.Lookups.Sum(l => l.SubTables.Count) ?? 0;
            Assert.IsTrue(subtables < References, subtables + " subtables were rewritten; the limit should have stopped the rewrite.");
        }
    }
}
