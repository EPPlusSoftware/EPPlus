/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/03/2026         EPPlus Software AB           Tests for the glyph closure work in subsetting
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Subsetting;
using EPPlus.Fonts.OpenType.Tables.Glyph;
using EPPlus.Fonts.OpenType.Tests.Helpers;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tests.Subsetting
{
    /// <summary>
    /// Tests that finding the glyphs a subset needs (components of composite glyphs and glyphs GSUB
    /// can substitute in) does work in proportion to the glyphs found, and that a malformed font that
    /// chains substitutions across many lookups is stopped at FontSubsettingContext.MaxLayoutSubsetWork.
    /// The GSUB fonts are Roboto-Regular.ttf with a crafted GSUB table appended to the end of the file.
    /// </summary>
    [TestClass]
    public class GlyphClosureLimitTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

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

        /// <summary>Returns Roboto with <paramref name="gsub"/> as its GSUB table.</summary>
        private static OpenTypeFont RobotoWithGsub(byte[] gsub)
        {
            var font = File.ReadAllBytes(Path.Combine(FontFolder, "Roboto-Regular.ttf"));
            int table = (font.Length + 3) & ~3;
            var bytes = new byte[table + gsub.Length];
            Array.Copy(font, bytes, font.Length);
            Array.Copy(gsub, 0, bytes, table, gsub.Length);
            int record = GsubTestFontBuilder.RecordPosition(bytes, "GSUB");
            WriteUInt32(bytes, record + 8, (uint)table);
            WriteUInt32(bytes, record + 12, (uint)gsub.Length);
            return new OpenTypeFont(bytes);
        }

        /// <summary>
        /// A GSUB with one SingleSubst format 2 lookup that substitutes glyph i with glyph i + 1 for
        /// every glyph below <paramref name="length"/>: a chain 0 -> 1 -> ... -> length.
        /// </summary>
        private static byte[] SingleLookupChain(int length)
        {
            const int lookupList = 10, lookup = 14, subtable = 22;
            int coverage = subtable + 6 + 2 * length;
            var t = new byte[coverage + 10];
            WriteUInt16(t, 0, 1);                                  // version 1.0, no ScriptList or FeatureList
            WriteUInt16(t, 8, lookupList);
            WriteUInt16(t, lookupList, 1);                         // one lookup
            WriteUInt16(t, lookupList + 2, lookup - lookupList);
            WriteUInt16(t, lookup, 1);                             // type 1, one subtable
            WriteUInt16(t, lookup + 4, 1);
            WriteUInt16(t, lookup + 6, subtable - lookup);
            WriteUInt16(t, subtable, 2);                           // format 2: coverage, count, substitutes
            WriteUInt16(t, subtable + 2, coverage - subtable);
            WriteUInt16(t, subtable + 4, length);
            for (int i = 0; i < length; i++)
                WriteUInt16(t, subtable + 6 + 2 * i, i + 1);
            WriteUInt16(t, coverage, 2);                           // coverage format 2: one range 0..length-1
            WriteUInt16(t, coverage + 2, 1);
            WriteUInt16(t, coverage + 4, 0);
            WriteUInt16(t, coverage + 6, length - 1);
            WriteUInt16(t, coverage + 8, 0);
            return t;
        }

        /// <summary>
        /// A GSUB with <paramref name="lookups"/> lookups, where lookup k substitutes glyph
        /// (lookups - k - 1) with glyph (lookups - k): a chain 0 -> 1 -> ... -> lookups listed in
        /// reverse order, so every pass over the lookups advances the chain a single step.
        /// </summary>
        private static byte[] ChainAcrossLookups(int lookups)
        {
            const int lookupList = 10;
            const int perLookup = 8 + 6 + 6;                       // lookup, SingleSubst format 1, coverage
            int first = lookupList + 2 + 2 * lookups;
            var t = new byte[first + perLookup * lookups];
            WriteUInt16(t, 0, 1);
            WriteUInt16(t, 8, lookupList);
            WriteUInt16(t, lookupList, lookups);
            for (int k = 0; k < lookups; k++)
            {
                int lookup = first + perLookup * k, subtable = lookup + 8, coverage = subtable + 6;
                WriteUInt16(t, lookupList + 2 + 2 * k, lookup - lookupList);
                WriteUInt16(t, lookup, 1);                         // type 1, one subtable
                WriteUInt16(t, lookup + 4, 1);
                WriteUInt16(t, lookup + 6, subtable - lookup);
                WriteUInt16(t, subtable, 1);                       // format 1: coverage, delta +1
                WriteUInt16(t, subtable + 2, coverage - subtable);
                WriteUInt16(t, subtable + 4, 1);
                WriteUInt16(t, coverage, 1);                       // coverage format 1: one glyph
                WriteUInt16(t, coverage + 2, 1);
                WriteUInt16(t, coverage + 4, lookups - k - 1);
            }
            return t;
        }

        [TestMethod]
        public void ResolveCompositeGlyphs_ChainOfComposites_ExaminesEachGlyphOnce()
        {
            // Glyph i is a composite of glyph i + 1: a chain of 2000 composite glyphs.
            const int length = 2000;
            var glyphs = new List<Glyph>();
            for (int i = 0; i < length; i++)
            {
                glyphs.Add(new Glyph
                {
                    Header = new GlyphHeader(-1, default),
                    CompositeData = new CompositeGlyph { Components = { new GlyphComponent { GlyphIndex = (ushort)(i + 1) } } }
                });
            }
            var glyphSet = new HashSet<ushort> { 0 };

            int examined = new GlyfTable(glyphs).ResolveCompositeGlyphsCountingExamined(glyphSet);

            Assert.AreEqual(length + 1, glyphSet.Count);
            Assert.AreEqual(length + 1, examined);
        }

        [TestMethod]
        public void Discover_SubstitutionChainInOneLookup_WorkGrowsLinearly()
        {
            const int length = 2000;
            var font = RobotoWithGsub(SingleLookupChain(length));
            var context = new FontSubsettingContext(font, new int[0]);
            context.IncludedGlyphs.Add(0);

            new GsubSubsetProcessor().Discover(context);

            for (int g = 0; g <= length; g++)
                Assert.IsTrue(context.IncludedGlyphs.Contains((ushort)g), "Glyph " + g + " of the chain is missing.");
            // One pass finds the chain and a second pass finds nothing new: about two units per glyph.
            Assert.IsTrue(context.LayoutSubsetWork <= 3 * (length + 1), "Closure work " + context.LayoutSubsetWork + " for a chain of " + length + ".");
        }

        [TestMethod]
        public void CreateSubset_ChainAcrossLookups_StopsAtWorkLimit()
        {
            const int lookups = 1000;
            const long limit = 10000;
            var font = RobotoWithGsub(ChainAcrossLookups(lookups));
            var context = new FontSubsettingContext(font, new int[0]) { MaxLayoutSubsetWork = limit };
            context.IncludedGlyphs.Add(0);

            new GsubSubsetProcessor().Discover(context);

            Assert.IsTrue(context.LayoutSubsetWorkExceeded);
            Assert.IsTrue(context.LayoutSubsetWork <= limit + 1, "Closure work " + context.LayoutSubsetWork + " beyond the limit " + limit + ".");
            Assert.IsTrue(context.IncludedGlyphs.Count < lookups, "The search should have stopped before the end of the chain.");

            // A subset made with the same limit is still a valid font. The limit is also used up for
            // rewriting GSUB and GPOS, so the subset can have no layout tables left.
            var subset = font.CreateSubset("a".ToCharArray(), new SubsetOptions { MaxLayoutSubsetWork = limit });
            var reparsed = new OpenTypeFont(subset.Serialize());
            Assert.IsTrue(reparsed.CmapTable.TryGetGlyphId('a', out _));
            Assert.IsTrue(subset.SubsetGlyphMapping.Count < lookups, "The subset should not contain the whole chain.");
        }

        [TestMethod]
        public void CreateSubset_ChainAcrossLookupsWithinLimit_IncludesWholeChain()
        {
            const int lookups = 50;
            var font = RobotoWithGsub(ChainAcrossLookups(lookups));

            var subset = font.CreateSubset("a".ToCharArray());

            for (int g = 0; g <= lookups; g++)
                Assert.IsTrue(subset.SubsetGlyphMapping.ContainsKey((ushort)g), "Glyph " + g + " of the chain is missing.");
        }
    }
}
