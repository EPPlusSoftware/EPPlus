/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/09/2026         EPPlus Software AB           CFF table: header, Top DICT and charset
 *************************************************************************************************/

namespace EPPlus.Fonts.OpenType.Tables.Cff
{
    /// <summary>
    /// The charset of a CFF font: a string ID (glyph name) for every glyph, or a CID for every
    /// glyph in a CID-keyed font. Glyph 0 (.notdef) is not stored in the charset and has value 0.
    /// </summary>
    public class CffCharset
    {
        /// <summary>Predefined charset ISOAdobe (charset offset 0).</summary>
        public const int PredefinedIsoAdobe = 0;

        /// <summary>Predefined charset Expert (charset offset 1).</summary>
        public const int PredefinedExpert = 1;

        /// <summary>Predefined charset ExpertSubset (charset offset 2).</summary>
        public const int PredefinedExpertSubset = 2;

        private readonly ushort[] _values;

        private CffCharset(bool isPredefined, int predefinedCharset, byte format, ushort[] values)
        {
            IsPredefined = isPredefined;
            PredefinedCharset = predefinedCharset;
            Format = format;
            _values = values;
        }

        internal static CffCharset CreatePredefined(int predefinedCharset)
        {
            return new CffCharset(true, predefinedCharset, 0, null);
        }

        internal static CffCharset Create(byte format, ushort[] values)
        {
            return new CffCharset(false, -1, format, values);
        }

        /// <summary>
        /// True if the font uses one of the predefined charsets instead of a charset in the table.
        /// A CID-keyed font always has a charset in the table.
        /// </summary>
        public bool IsPredefined { get; }

        /// <summary>
        /// The predefined charset (<see cref="PredefinedIsoAdobe"/>, <see cref="PredefinedExpert"/>
        /// or <see cref="PredefinedExpertSubset"/>), or -1 if the charset is in the table.
        /// </summary>
        public int PredefinedCharset { get; }

        /// <summary>
        /// The format of the charset in the table: 0 (one value per glyph), 1 or 2 (ranges).
        /// </summary>
        public byte Format { get; }

        /// <summary>
        /// Number of glyphs the charset covers, or 0 for a predefined charset.
        /// </summary>
        public int Count => _values == null ? 0 : _values.Length;

        /// <summary>
        /// Returns the string ID, or the CID in a CID-keyed font, of a glyph.
        /// </summary>
        /// <param name="glyphId">A glyph ID less than <see cref="Count"/>.</param>
        public ushort GetValue(int glyphId)
        {
            return _values[glyphId];
        }
    }
}
