/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/04/2026         EPPlus Software AB           Kerning pairs of a kern table, built once per font
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Kern;
using System;
using System.Collections.Generic;

namespace EPPlus.Fonts.OpenType.TextShaping.Kerning
{
    /// <summary>
    /// The horizontal kerning pairs of a legacy 'kern' table as two sorted arrays, searched with a
    /// binary search. Built once per <see cref="KernTable"/> and shared by every shaper of the
    /// font, so creating a shaper does not copy the font's kerning pairs. About 6 bytes per pair.
    /// </summary>
    internal sealed class KernPairLookup
    {
        internal static readonly KernPairLookup Empty = new KernPairLookup(new uint[0], new short[0]);

        private readonly uint[] _keys;
        private readonly short[] _values;

        private KernPairLookup(uint[] keys, short[] values)
        {
            _keys = keys;
            _values = values;
        }

        internal int Count => _keys.Length;

        /// <summary>
        /// Returns the kerning value for the pair, or 0 when the pair is not kerned.
        /// </summary>
        internal short GetKerning(ushort leftGlyph, ushort rightGlyph)
        {
            int index = Array.BinarySearch(_keys, PairKey(leftGlyph, rightGlyph));
            return index >= 0 ? _values[index] : (short)0;
        }

        /// <summary>
        /// Collects the pairs of every Format 0 subtable (the coverage direction bits are not
        /// checked). Pairs with value 0 are left out. When a pair occurs more than once, the last
        /// non-zero value wins.
        /// </summary>
        internal static KernPairLookup Build(KernTable kernTable)
        {
            if (kernTable?.SubTables == null)
                return Empty;

            var pairs = new Dictionary<uint, short>();
            foreach (var subtable in kernTable.SubTables)
            {
                if (subtable == null || subtable.coverage.Format != 0 || subtable.Format0Subtable?.Pairs == null)
                    continue;

                foreach (var pair in subtable.Format0Subtable.Pairs)
                {
                    if (pair != null && pair.value != 0)
                        pairs[PairKey(pair.left, pair.right)] = pair.value;
                }
            }

            if (pairs.Count == 0)
                return Empty;

            var keys = new uint[pairs.Count];
            var values = new short[pairs.Count];
            int i = 0;
            foreach (var kv in pairs)
            {
                keys[i] = kv.Key;
                values[i] = kv.Value;
                i++;
            }
            Array.Sort(keys, values);
            return new KernPairLookup(keys, values);
        }

        private static uint PairKey(ushort leftGlyph, ushort rightGlyph)
        {
            return ((uint)leftGlyph << 16) | rightGlyph;
        }
    }
}
