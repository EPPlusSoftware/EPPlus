/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  11/30/2026         EPPlus Software AB           Tests for malformed format 4 segments
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Cmap;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tests.Tables.Cmap
{
    /// <summary>
    /// Tests that CmapSubtable4.GetGlyphMappings() stays bounded for overlapping or invalid
    /// segments, and agrees with MapCodePointToGlyph. The subtables are built by hand.
    /// </summary>
    [TestClass]
    public class CmapSubtable4Tests
    {
        private static CmapSubtable4 CreateSubtable(
            ushort[] startCode, ushort[] endCode, short[] idDelta, ushort[] idRangeOffset,
            ushort[]? glyphIdArray = null)
        {
            return new CmapSubtable4
            {
                StartCode = startCode,
                EndCode = endCode,
                IdDelta = idDelta,
                IdRangeOffset = idRangeOffset,
                GlyphIdArray = glyphIdArray ?? new ushort[0],
                SegCountX2 = (ushort)(endCode.Length * 2)
            };
        }

        [TestMethod]
        [Timeout(5000)]
        public void GetGlyphMappings_ManyOverlappingFullRangeSegments_NoDuplicates()
        {
            // 1000 segments covering 0x0000-0xFFFE, followed by the required 0xFFFF segment.
            const int overlapping = 1000;
            int segCount = overlapping + 1;
            var start = new ushort[segCount];
            var end = new ushort[segCount];
            var delta = new short[segCount];
            var rangeOffset = new ushort[segCount];
            for (int i = 0; i < overlapping; i++)
            {
                start[i] = 0x0000;
                end[i] = 0xFFFE;
                delta[i] = 1;
            }
            start[overlapping] = 0xFFFF;
            end[overlapping] = 0xFFFF;
            delta[overlapping] = 1;     // maps to glyph 0, i.e. not mapped

            var mappings = CreateSubtable(start, end, delta, rangeOffset).GetGlyphMappings();

            Assert.AreEqual(65535, mappings.CharCodeToGlyphIndex.Count);
            int reverseEntries = mappings.GlyphIndexToCharCodes.Values.Sum(l => l.Count);
            Assert.AreEqual(65535, reverseEntries);
        }

        [TestMethod]
        [Timeout(5000)]
        public void GetGlyphMappings_OverlappingSegments_MatchesMapCodePointToGlyph()
        {
            // Two segments both covering A-Z with different deltas.
            var subtable = CreateSubtable(
                new ushort[] { 'A', 'A', 0xFFFF },
                new ushort[] { 'Z', 'Z', 0xFFFF },
                new short[] { 1, 100, 1 },
                new ushort[] { 0, 0, 0 });

            var mappings = subtable.GetGlyphMappings();

            Assert.AreEqual(26, mappings.CharCodeToGlyphIndex.Count);
            for (uint c = 'A'; c <= 'Z'; c++)
            {
                Assert.AreEqual((ushort)(c + 1), mappings.CharCodeToGlyphIndex[c], $"U+{c:X4}");
                Assert.AreEqual(subtable.MapCodePointToGlyph((int)c), mappings.CharCodeToGlyphIndex[c], $"U+{c:X4}");
            }
        }

        [TestMethod]
        [Timeout(5000)]
        public void GetGlyphMappings_EndBeforeStart_SegmentIsIgnored()
        {
            var subtable = CreateSubtable(
                new ushort[] { 0x50, 0xFFFF },
                new ushort[] { 0x40, 0xFFFF },
                new short[] { 0, 1 },
                new ushort[] { 0, 0 });

            var mappings = subtable.GetGlyphMappings();

            Assert.AreEqual(0, mappings.CharCodeToGlyphIndex.Count);
            Assert.AreEqual(0, mappings.GlyphIndexToCharCodes.Count);
        }

        [TestMethod]
        [Timeout(5000)]
        public void GetGlyphMappings_ValidSegmentsWithGlyphIdArray_MappedAsBefore()
        {
            // Segment 0: A-C via GlyphIdArray. idRangeOffset 4 -> index = 4/2 + (c - start) - (2 - 0) = c - start.
            var subtable = CreateSubtable(
                new ushort[] { 'A', 0xFFFF },
                new ushort[] { 'C', 0xFFFF },
                new short[] { 0, 1 },
                new ushort[] { 4, 0 },
                new ushort[] { 10, 11, 12 });

            var mappings = subtable.GetGlyphMappings();

            Assert.AreEqual(3, mappings.CharCodeToGlyphIndex.Count);
            Assert.AreEqual((ushort)10, mappings.CharCodeToGlyphIndex['A']);
            Assert.AreEqual((ushort)11, mappings.CharCodeToGlyphIndex['B']);
            Assert.AreEqual((ushort)12, mappings.CharCodeToGlyphIndex['C']);
            for (uint c = 'A'; c <= 'C'; c++)
                Assert.AreEqual(subtable.MapCodePointToGlyph((int)c), mappings.CharCodeToGlyphIndex[c]);
        }
    }
}
