/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/04/2026         EPPlus Software AB           Tests for the shared kern pair lookup
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Kern;
using EPPlus.Fonts.OpenType.TextShaping.Kerning;
using System.Collections.Generic;
using System.IO;

namespace EPPlus.Fonts.OpenType.Tests.TextShaping.Kerning
{
    [TestClass]
    public class KernPairLookupTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        [TestMethod]
        public void Lookup_MatchesDictionaryRule_ForManyPairs()
        {
            // Overlapping pairs and zero values across three subtables. Only the subtable format
            // is checked, not the horizontal bit, as before. No font in the test folder has a
            // kern table, so the table is built here.
            var rnd = new System.Random(7);
            var table = new KernTable();
            table.SubTables.Add(Subtable(0x0001, RandomPairs(rnd, 3000)));
            table.SubTables.Add(Subtable(0x0001, RandomPairs(rnd, 3000)));
            table.SubTables.Add(Subtable(0x0000, RandomPairs(rnd, 500)));

            var expected = ExpectedPairs(table);
            var provider = new LegacyKerningProvider(table);

            Assert.AreEqual(expected.Count, table.GetPairLookup().Count);
            for (int left = 0; left < 64; left++)
            {
                for (int right = 0; right < 64; right++)
                {
                    expected.TryGetValue(((uint)left << 16) | (uint)right, out short value);
                    Assert.AreEqual(value, provider.GetKerning((ushort)left, (ushort)right), left + "/" + right);
                }
            }
        }

        private static KerningPair[] RandomPairs(System.Random rnd, int count)
        {
            var pairs = new KerningPair[count];
            for (int i = 0; i < count; i++)
            {
                pairs[i] = new KerningPair(null)
                {
                    left = (ushort)rnd.Next(64),
                    right = (ushort)rnd.Next(64),
                    value = (short)(rnd.Next(5) == 0 ? 0 : rnd.Next(-200, 200))
                };
            }
            return pairs;
        }

        [TestMethod]
        public void Lookup_IsBuiltOncePerTable()
        {
            var table = TableWithPairs(new KerningPair(null) { left = 1, right = 2, value = -40 });

            Assert.AreSame(table.GetPairLookup(), table.GetPairLookup());
            Assert.AreEqual((short)-40, new LegacyKerningProvider(table).GetKerning(1, 2));
        }

        [TestMethod]
        public void Lookup_LastNonZeroValueWins_ZeroValuesIgnored()
        {
            var table = TableWithPairs(
                new KerningPair(null) { left = 1, right = 2, value = -40 },
                new KerningPair(null) { left = 1, right = 2, value = -10 },
                new KerningPair(null) { left = 1, right = 2, value = 0 },
                new KerningPair(null) { left = 3, right = 4, value = 0 });
            var provider = new LegacyKerningProvider(table);

            Assert.AreEqual((short)-10, provider.GetKerning(1, 2));
            Assert.AreEqual((short)0, provider.GetKerning(3, 4));
            Assert.AreEqual((short)0, provider.GetKerning(2, 1));
            Assert.AreEqual(1, table.GetPairLookup().Count);
        }

        /// <summary>
        /// The rule of the dictionary LegacyKerningProvider used to build for every shaper:
        /// Format 0 subtables in order, zero values skipped, the last value wins.
        /// </summary>
        private static Dictionary<uint, short> ExpectedPairs(KernTable kern)
        {
            var pairs = new Dictionary<uint, short>();
            foreach (var subtable in kern.SubTables)
            {
                if (subtable.coverage.Format != 0 || subtable.Format0Subtable?.Pairs == null)
                    continue;
                foreach (var pair in subtable.Format0Subtable.Pairs)
                {
                    if (pair.value != 0)
                        pairs[((uint)pair.left << 16) | pair.right] = pair.value;
                }
            }
            return pairs;
        }

        private static KernTable TableWithPairs(params KerningPair[] pairs)
        {
            var table = new KernTable();
            table.SubTables.Add(Subtable(0x0001, pairs));
            return table;
        }

        /// <summary>
        /// A Format 0 subtable. Coverage 0x0001 is horizontal, 0x0000 vertical; both are format 0.
        /// </summary>
        private static KernSubTable Subtable(ushort coverage, KerningPair[] pairs)
        {
            var bytes = new byte[] { (byte)(coverage >> 8), (byte)coverage };
            return new KernSubTable
            {
                coverage = new KernCoverage(new FontsBinaryReader(new MemoryStream(bytes))),
                Format0Subtable = new KernSubTableFormat0(null) { nPairs = (ushort)pairs.Length, Pairs = pairs }
            };
        }
    }
}
