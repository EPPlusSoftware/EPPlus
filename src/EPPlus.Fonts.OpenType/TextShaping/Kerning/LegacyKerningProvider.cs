/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/04/2026         EPPlus Software AB           Pairs shared per font instead of copied per shaper
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Kern;

namespace EPPlus.Fonts.OpenType.TextShaping.Kerning
{
    /// <summary>
    /// Provides kerning from legacy 'kern' table (pre-OpenType).
    /// Used as fallback when GPOS is not available.
    /// </summary>
    internal class LegacyKerningProvider
    {
        // Shared by every shaper of the font; see KernTable.GetPairLookup.
        private readonly KernPairLookup _pairs;

        public LegacyKerningProvider(KernTable kernTable)
        {
            _pairs = kernTable != null ? kernTable.GetPairLookup() : KernPairLookup.Empty;
        }

        /// <summary>
        /// Gets kerning adjustment for a glyph pair from kern table.
        /// </summary>
        public short GetKerning(ushort leftGlyph, ushort rightGlyph)
        {
            return _pairs.GetKerning(leftGlyph, rightGlyph);
        }
    }
}
