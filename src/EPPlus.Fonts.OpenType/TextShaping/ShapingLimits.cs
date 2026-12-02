/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Limits for malformed fonts in text shaping
 *************************************************************************************************/
namespace EPPlus.Fonts.OpenType.TextShaping
{
    /// <summary>
    /// Limits that keep text shaping proportional to the size of the font for malformed fonts.
    /// </summary>
    internal static class ShapingLimits
    {
        /// <summary>
        /// Maximum number of subtable references (feature record x lookup index x subtable) a shaping
        /// processor examines when it collects the lookups for the features it handles. A font can list
        /// the same lookup many times in a feature and give that lookup many offsets to the same small
        /// subtable, so the number of references can grow with the square of the table size. Real fonts
        /// have at most 9938 (Gabriola GSUB, measured on 600 font faces). References beyond the limit
        /// are ignored.
        /// </summary>
        internal const int MaxSubtableReferences = 65536;
    }
}
