/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Tests for malformed ligature substitution coverage
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Gsub.Data.Lookups;
using EPPlus.Fonts.OpenType.Tables.Gsub.IO;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Collections.Generic;
using System.IO;

namespace EPPlus.Fonts.OpenType.Tests.Tables.Gsub
{
    /// <summary>
    /// Tests that LigatureSubstSubTableDeserializer only expands as many coverage glyphs as there
    /// are ligature sets (so overlapping format 2 ranges cannot blow up memory), tolerates a glyph
    /// listed twice in the coverage, and maps valid subtables as before. Bytes are built by hand.
    /// </summary>
    [TestClass]
    public class LigatureSubstSubTableDeserializerTests
    {
        private static void Write(List<byte> bytes, ushort v)
        {
            bytes.Add((byte)(v >> 8));
            bytes.Add((byte)v);
        }

        /// <summary>
        /// Builds a ligature substitution subtable with one ligature set per entry in
        /// <paramref name="ligatureGlyphs"/>. Each set holds one two-component ligature
        /// (second component glyph 7) producing the given glyph. The coverage table is placed last.
        /// </summary>
        private static byte[] BuildSubtable(byte[] coverage, params ushort[] ligatureGlyphs)
        {
            int setCount = ligatureGlyphs.Length;
            int headerSize = 6 + 2 * setCount;
            const int setSize = 10; // LigatureCount, offset, LigatureGlyph, ComponentCount, one component
            int coverageOffset = headerSize + setCount * setSize;

            var bytes = new List<byte>();
            Write(bytes, 1);                       // SubstFormat
            Write(bytes, (ushort)coverageOffset);  // Coverage offset
            Write(bytes, (ushort)setCount);        // LigSetCount
            for (int i = 0; i < setCount; i++)
                Write(bytes, (ushort)(headerSize + i * setSize));
            foreach (var ligatureGlyph in ligatureGlyphs)
            {
                Write(bytes, 1);              // LigatureCount
                Write(bytes, 4);              // Ligature offset (from set start)
                Write(bytes, ligatureGlyph);  // LigatureGlyph
                Write(bytes, 2);              // ComponentCount
                Write(bytes, 7);              // Second component
            }
            bytes.AddRange(coverage);
            return bytes.ToArray();
        }

        private static byte[] CoverageFormat1(params ushort[] glyphs)
        {
            var bytes = new List<byte>();
            Write(bytes, 1);
            Write(bytes, (ushort)glyphs.Length);
            foreach (var g in glyphs) Write(bytes, g);
            return bytes.ToArray();
        }

        private static byte[] CoverageFormat2(params (ushort start, ushort end, ushort startIndex)[] ranges)
        {
            var bytes = new List<byte>();
            Write(bytes, 2);
            Write(bytes, (ushort)ranges.Length);
            foreach (var r in ranges)
            {
                Write(bytes, r.start);
                Write(bytes, r.end);
                Write(bytes, r.startIndex);
            }
            return bytes.ToArray();
        }

        private static LigatureSubstSubTable Deserialize(byte[] bytes)
        {
            using var reader = new FontsBinaryReader(new MemoryStream(bytes));
            return new LigatureSubstSubTableDeserializer(reader).Deserialize(0);
        }

        [TestMethod]
        [Timeout(5000)]
        public void Deserialize_OverlappingCoverageRanges_ExpandsOnlyLigatureSetCount()
        {
            // 65535 ranges each covering every glyph: fully expanded that is over 4 billion glyphs.
            var ranges = new (ushort, ushort, ushort)[65535];
            for (int i = 0; i < ranges.Length; i++)
                ranges[i] = (0, 65535, 0);

            var subTable = Deserialize(BuildSubtable(CoverageFormat2(ranges), 99));

            Assert.AreEqual(1, subTable.LigatureSets.Count);
            Assert.AreEqual(99, subTable.LigatureSets[0].Ligatures[0].LigatureGlyph);
        }

        [TestMethod]
        [Timeout(5000)]
        public void Deserialize_DuplicateGlyphInCoverage_KeepsFirstSet()
        {
            var subTable = Deserialize(BuildSubtable(CoverageFormat1(5, 5), 100, 200));

            Assert.AreEqual(1, subTable.LigatureSets.Count);
            Assert.AreEqual(100, subTable.LigatureSets[5].Ligatures[0].LigatureGlyph);
        }

        [TestMethod]
        [Timeout(5000)]
        public void Deserialize_ValidSubtable_MapsLigatureSetsAsBefore()
        {
            var subTable = Deserialize(BuildSubtable(CoverageFormat2((5, 6, 0)), 100, 200));

            Assert.AreEqual(2, subTable.LigatureSets.Count);
            var first = subTable.LigatureSets[5].Ligatures[0];
            var second = subTable.LigatureSets[6].Ligatures[0];
            Assert.AreEqual(100, first.LigatureGlyph);
            CollectionAssert.AreEqual(new ushort[] { 7 }, first.Components);
            Assert.AreEqual(200, second.LigatureGlyph);
            CollectionAssert.AreEqual(new ushort[] { 7 }, second.Components);
        }
    }
}
