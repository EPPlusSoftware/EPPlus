/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/
  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/16/2026         EPPlus Software AB           Character spacing and small caps in layout
 *************************************************************************************************/
using System.Globalization;

namespace EPPlus.Fonts.OpenType.Integration.DataHolders
{
    /// <summary>
    /// Character spacing and small capitals of a rich text fragment, applied when the
    /// <see cref="RichText.LayoutSystem"/> measures the fragment.
    /// Fragments that do not implement it are measured without either.
    /// </summary>
    public interface ITextCharacterLayout
    {
        /// <summary>
        /// Points added after each character (the spc attribute of a run, in points).
        /// A negative value condenses the text.
        /// </summary>
        double Spacing { get; }

        /// <summary>
        /// Lowercase letters are drawn as capitals at <see cref="TextCharacterLayout.SmallCapsScale"/>
        /// of the font size (cap="small"). Other characters keep their size.
        /// </summary>
        bool SmallCaps { get; }
    }

    /// <summary>
    /// The rules shared by layout and output for character spacing and small capitals, so the text
    /// is drawn with the widths it was measured with.
    /// </summary>
    public static class TextCharacterLayout
    {
        /// <summary>
        /// The size of the small capitals relative to the font size.
        /// </summary>
        public const double SmallCapsScale = 0.8;

        /// <summary>
        /// True if the character at <paramref name="index"/> starts a character that gets the
        /// character spacing: not the second half of a surrogate pair, not a combining mark and not
        /// a line break.
        /// </summary>
        public static bool IsSpacedCharacter(string text, int index)
        {
            var c = text[index];
            if (char.IsLowSurrogate(c) || c == '\n' || c == '\r')
            {
                return false;
            }
            switch (CharUnicodeInfo.GetUnicodeCategory(c))
            {
                case UnicodeCategory.NonSpacingMark:
                case UnicodeCategory.EnclosingMark:
                case UnicodeCategory.SpacingCombiningMark:
                case UnicodeCategory.Format:
                    return false;
                default:
                    return true;
            }
        }

        /// <summary>
        /// The number of characters in <paramref name="text"/> that get the character spacing, see
        /// <see cref="IsSpacedCharacter"/>.
        /// </summary>
        public static int CountSpacedCharacters(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return 0;
            }
            var count = 0;
            for (var i = 0; i < text.Length; i++)
            {
                if (IsSpacedCharacter(text, i))
                {
                    count++;
                }
            }
            return count;
        }

        /// <summary>
        /// True if small caps draws the character as a reduced capital: a lowercase letter with an
        /// uppercase form.
        /// </summary>
        public static bool IsSmallCapsLetter(char c)
        {
            return char.IsLower(c) && char.ToUpperInvariant(c) != c;
        }
    }
}
