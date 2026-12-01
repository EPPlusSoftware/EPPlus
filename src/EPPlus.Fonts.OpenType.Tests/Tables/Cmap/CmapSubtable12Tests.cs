/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  11/30/2026         EPPlus Software AB           Tests for malformed format 12 groups
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Cmap;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tests.Tables.Cmap
{
    /// <summary>
    /// Tests that CmapSubtable12.GetGlyphMappings() stays bounded for malformed groups
    /// (endCharCode = 0xFFFFFFFF, end before start, overlapping groups).
    /// The subtables are built by hand so no font file is needed.
    /// </summary>
    [TestClass]
    public class CmapSubtable12Tests
    {
        private static CmapSubtable12 CreateSubtable(params (uint start, uint end, uint glyph)[] groups)
        {
            var subtable = new CmapSubtable12();
            foreach (var g in groups)
            {
                subtable.Groups.Add(new SequencialMapGroup
                {
                    StartCharCode = g.start,
                    EndCharCode = g.end,
                    StartGlyphId = g.glyph
                });
            }
            subtable.NumGroups = (uint)groups.Length;
            return subtable;
        }

        [TestMethod]
        [Timeout(5000)]
        public void GetGlyphMappings_EndCharCodeMaxUInt_TerminatesAndClampsToUnicodeMax()
        {
            var subtable = CreateSubtable((0x10FFF0u, 0xFFFFFFFFu, 1u));

            var mappings = subtable.GetGlyphMappings();

            Assert.AreEqual(16, mappings.CharCodeToGlyphIndex.Count);
            Assert.AreEqual(0x10FFFFu, mappings.CharCodeToGlyphIndex.Keys.Max());
            Assert.AreEqual((ushort)16, mappings.CharCodeToGlyphIndex[0x10FFFF]);
        }

        [TestMethod]
        [Timeout(5000)]
        public void GetGlyphMappings_EndBeforeStart_GroupIsIgnored()
        {
            var subtable = CreateSubtable((0x50u, 0x40u, 1u));

            var mappings = subtable.GetGlyphMappings();

            Assert.AreEqual(0, mappings.CharCodeToGlyphIndex.Count);
            Assert.AreEqual(0, mappings.GlyphIndexToCharCodes.Count);
        }

        [TestMethod]
        [Timeout(5000)]
        public void GetGlyphMappings_OverlappingGroups_FirstGroupWinsAndNoDuplicates()
        {
            // Both groups cover A-Z, with different glyph ids.
            var subtable = CreateSubtable(
                ((uint)'A', (uint)'Z', 10u),
                ((uint)'A', (uint)'Z', 100u));

            var mappings = subtable.GetGlyphMappings();

            Assert.AreEqual(26, mappings.CharCodeToGlyphIndex.Count);
            Assert.AreEqual((ushort)10, mappings.CharCodeToGlyphIndex['A']);
            Assert.AreEqual((ushort)35, mappings.CharCodeToGlyphIndex['Z']);

            // Each code point must occur exactly once in the reverse mapping.
            var allCharCodes = mappings.GlyphIndexToCharCodes.Values.SelectMany(l => l).ToList();
            Assert.AreEqual(26, allCharCodes.Count);
            Assert.AreEqual(26, allCharCodes.Distinct().Count());
        }

        [TestMethod]
        [Timeout(5000)]
        public void GetGlyphMappings_ValidGroups_MappedAsBefore()
        {
            var subtable = CreateSubtable(
                (0x41u, 0x43u, 5u),          // A, B, C -> 5, 6, 7
                (0x1F600u, 0x1F601u, 20u));  // two emoji -> 20, 21

            var mappings = subtable.GetGlyphMappings();

            Assert.AreEqual(5, mappings.CharCodeToGlyphIndex.Count);
            Assert.AreEqual((ushort)5, mappings.CharCodeToGlyphIndex[0x41]);
            Assert.AreEqual((ushort)6, mappings.CharCodeToGlyphIndex[0x42]);
            Assert.AreEqual((ushort)7, mappings.CharCodeToGlyphIndex[0x43]);
            Assert.AreEqual((ushort)20, mappings.CharCodeToGlyphIndex[0x1F600]);
            Assert.AreEqual((ushort)21, mappings.CharCodeToGlyphIndex[0x1F601]);
        }
    }
}
