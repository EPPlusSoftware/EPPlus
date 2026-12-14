/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/09/2026         EPPlus Software AB           Initial implementation
 *************************************************************************************************/
namespace EPPlus.Fonts.OpenType
{
    /// <summary>
    /// Optional addition to <see cref="IFontProvider"/> for a provider that has an emoji font.
    /// The text shaper uses it for the parts of an emoji sequence that are not emoji on their
    /// own, such as the keycap U+20E3, which a lookup per code point cannot route to the emoji
    /// font. A provider without it still gets these parts from the font of the preceding glyph.
    /// </summary>
    internal interface IEmojiFontProvider
    {
        /// <summary>
        /// Tries to find the code point in the provider's emoji font.
        /// </summary>
        /// <param name="codePoint">Unicode code point</param>
        /// <param name="font">The emoji font, if it has the glyph</param>
        /// <param name="glyphId">The glyph ID in that font</param>
        /// <returns>True if the emoji font has a glyph for the code point</returns>
        bool TryGetEmojiGlyph(uint codePoint, out OpenTypeFont font, out ushort glyphId);
    }
}
