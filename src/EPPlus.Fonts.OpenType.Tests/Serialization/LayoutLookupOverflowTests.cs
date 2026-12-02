/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Tests for GSUB/GPOS lookup lists over 64 KB
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Coverage;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Lookups;
using EPPlus.Fonts.OpenType.Tables.Gpos;
using EPPlus.Fonts.OpenType.Tables.Gpos.Data.Lookups.LookupType2;
using EPPlus.Fonts.OpenType.Tables.Gsub.Data.Lookups;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace EPPlus.Fonts.OpenType.Tests.Serialization
{
    /// <summary>
    /// Tests that a GSUB or GPOS lookup list too large for 16-bit offsets is written with Extension
    /// lookups (32-bit offsets), and that lists that fit are written as before, without them.
    /// </summary>
    [TestClass]
    public class LayoutLookupOverflowTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private static OpenTypeFont LoadTestFont(string fileName)
        {
            return new OpenTypeFont(File.ReadAllBytes(Path.Combine(FontFolder, fileName)));
        }

        /// <summary>XAdvance adjustments for the pair: for every lookup, the first matching subtable applies.</summary>
        private static (int first, int second) Kerning(GposTable gpos, ushort a, ushort b)
        {
            int first = 0, second = 0;
            foreach (var lookup in gpos.LookupList.Lookups)
            {
                foreach (var subtable in lookup.SubTables)
                {
                    if (subtable is PairPosSubTable pairPos && pairPos.TryGetPairAdjustment(a, b, out var value1, out var value2))
                    {
                        first += value1?.XAdvance ?? 0;
                        second += value2?.XAdvance ?? 0;
                        break;
                    }
                }
            }
            return (first, second);
        }

        private static string CharRange(params (int first, int last)[] ranges)
        {
            var sb = new StringBuilder();
            foreach (var (first, last) in ranges)
                for (int c = first; c <= last; c++)
                    sb.Append((char)c);
            return sb.ToString();
        }

        private static int ReadUInt16(byte[] b, int pos) => (b[pos] << 8) | b[pos + 1];

        private static long ReadUInt32(byte[] b, int pos) =>
            ((long)b[pos] << 24) | ((long)b[pos + 1] << 16) | ((long)b[pos + 2] << 8) | b[pos + 3];

        [TestMethod]
        [Timeout(60000)]
        public void Subset_LargeGpos_RoundTripsWithSameKerning()
        {
            // The GPOS of this subset is about 85 KB. Oi itself uses an Extension lookup for that.
            var font = LoadTestFont("Oi-Regular.ttf");
            string text = CharRange((0x20, 0x7E), (0xA0, 0x17F), (0x391, 0x3C9), (0x410, 0x44F));

            var subset = font.CreateSubset(text.ToCharArray());
            var reparsed = new OpenTypeFont(subset.Serialize());

            Assert.IsTrue(reparsed.GposTable.LookupList.Lookups.Any(l => l.LookupType == 9),
                "A GPOS lookup list over 64 KB must be written with Extension lookups.");
            var map = subset.SubsetGlyphMapping;
            foreach (var a in map.Keys)
            {
                foreach (var b in map.Keys)
                {
                    var expected = Kerning(font.GposTable, a, b);
                    var actual = Kerning(reparsed.GposTable, map[a], map[b]);
                    if (expected != actual)
                        Assert.Fail($"Pair {a}-{b}: expected {expected}, got {actual}.");
                }
            }
        }

        [TestMethod]
        [Timeout(10000)]
        public void Subset_SmallLayoutTables_WrittenWithoutExtensionLookups()
        {
            var font = LoadTestFont("Roboto-Regular.ttf");

            var subset = font.CreateSubset("Hello".ToCharArray());
            var reparsed = new OpenTypeFont(subset.Serialize());

            Assert.IsTrue(reparsed.GposTable.LookupList.Lookups.Count > 0);
            Assert.IsFalse(reparsed.GposTable.LookupList.Lookups.Any(l => l.LookupType == 9));
            Assert.IsFalse(reparsed.GsubTable.LookupList.Lookups.Any(l => l.LookupType == 7));
        }

        [TestMethod]
        [Timeout(10000)]
        public void LookupList_OverflowingGsub_WrittenAsExtensionLookups()
        {
            // Three lookups of about 60 KB each: the third lookup starts beyond 64 KB.
            const int glyphCount = 30000;
            var list = new LookupListTable { ExtensionLookupType = 7 };
            for (int i = 0; i < 3; i++)
            {
                int start = 1000 * (i + 1);
                var glyphs = Enumerable.Range(start, glyphCount).Select(g => (ushort)g).ToList();
                list.Lookups.Add(new LookupTable
                {
                    LookupType = 1,
                    SubTables = new List<FontTableElement>
                    {
                        new SingleSubstSubTableFormat2
                        {
                            SubtableFormat = 2,
                            Coverage = CoverageTableFormat2.CreateCoverageFormat2(glyphs),
                            GlyphCount = glyphCount,
                            SubstituteGlyphIDs = glyphs.Select(g => (ushort)(g + 1)).ToArray()
                        }
                    }
                });
            }

            byte[] bytes;
            using (var stream = new MemoryStream())
            using (var writer = new FontsBinaryWriter(stream))
            {
                list.Serialize(writer);
                writer.Flush();
                bytes = stream.ToArray();
            }

            Assert.AreEqual(3, ReadUInt16(bytes, 0));
            for (int i = 0; i < 3; i++)
            {
                int lookup = ReadUInt16(bytes, 2 + 2 * i);
                Assert.AreEqual(7, ReadUInt16(bytes, lookup), "Lookup type must be Extension Substitution.");
                Assert.AreEqual(1, ReadUInt16(bytes, lookup + 4), "One subtable.");
                int extension = lookup + ReadUInt16(bytes, lookup + 6);
                Assert.AreEqual(1, ReadUInt16(bytes, extension), "Extension format.");
                Assert.AreEqual(1, ReadUInt16(bytes, extension + 2), "Inner lookup type: single substitution.");
                int subTable = (int)(extension + ReadUInt32(bytes, extension + 4));
                Assert.AreEqual(2, ReadUInt16(bytes, subTable), "Single substitution format 2.");
                Assert.AreEqual(glyphCount, ReadUInt16(bytes, subTable + 4));
                int start = 1000 * (i + 1);
                Assert.AreEqual(start + 1, ReadUInt16(bytes, subTable + 6), "First substitute glyph.");
                int coverage = subTable + ReadUInt16(bytes, subTable + 2);
                Assert.AreEqual(2, ReadUInt16(bytes, coverage), "Coverage format 2.");
                Assert.AreEqual(start, ReadUInt16(bytes, coverage + 4), "First covered glyph.");
            }
        }
    }
}
