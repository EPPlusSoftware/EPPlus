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
using System;

namespace EPPlus.Fonts.OpenType.Tables.Cff
{
    /// <summary>
    /// Represents the OpenType 'CFF ' (Compact Font Format) table, which holds the glyph outlines
    /// of a font with PostScript outlines (sfnt version 'OTTO').
    /// Source: https://learn.microsoft.com/en-us/typography/opentype/spec/cff and Adobe Technical
    /// Note #5176, The Compact Font Format Specification.
    /// <para>
    /// Only the parts that are used are read: the header, the font name, the Top DICT, the number
    /// of glyphs and the charset. The charstrings and subroutines, which are nearly the whole table,
    /// are not read, so a large CJK font does not keep its outlines in memory. The table is
    /// therefore not serialized from this model; the font serializer copies its bytes from the font
    /// file unchanged.
    /// </para>
    /// </summary>
    public class CffTable : FontTableBase
    {
        public override string Name => TableNames.Cff;

        /// <summary>
        /// Optional table - a font has either TrueType outlines (glyf) or CFF outlines.
        /// </summary>
        public override bool IsEssentialTable => false;

        // --- Header ---

        /// <summary>
        /// Major version of the CFF format. Always 1; CFF version 2 is the separate 'CFF2' table.
        /// </summary>
        public byte MajorVersion { get; internal set; }

        /// <summary>
        /// Minor version of the CFF format.
        /// </summary>
        public byte MinorVersion { get; internal set; }

        /// <summary>
        /// Size of the header in bytes. The Name INDEX starts at this offset.
        /// </summary>
        public byte HeaderSize { get; internal set; }

        /// <summary>
        /// The absolute offset size declared in the header (1 to 4).
        /// </summary>
        public byte OffSize { get; internal set; }

        // --- Name INDEX ---

        /// <summary>
        /// Number of fonts in the font set. A CFF table in an OpenType font holds exactly one.
        /// </summary>
        public int FontCount { get; internal set; }

        /// <summary>
        /// The PostScript name of the font, from the Name INDEX.
        /// </summary>
        public string FontName { get; internal set; }

        // --- Top DICT ---

        /// <summary>
        /// The Top DICT of the font: global font information and the offsets of the font's
        /// other structures.
        /// </summary>
        public CffTopDict TopDict { get; internal set; }

        /// <summary>
        /// True if the font is CID-keyed (its Top DICT starts with the ROS operator). The glyphs of
        /// a CID-keyed font are identified by CID, as given by the charset, instead of by name.
        /// </summary>
        public bool IsCidKeyed => TopDict != null && TopDict.IsCidKeyed;

        // --- CharStrings INDEX ---

        /// <summary>
        /// Number of glyphs, which is the number of entries in the CharStrings INDEX.
        /// </summary>
        public int GlyphCount { get; internal set; }

        // --- Charset ---

        /// <summary>
        /// The charset: the glyph name (string ID) of every glyph, or the CID of every glyph in a
        /// CID-keyed font.
        /// </summary>
        public CffCharset Charset { get; internal set; }

        /// <summary>
        /// Returns the CID of a glyph. In a CID-keyed font the charset assigns a CID to every glyph,
        /// and a PDF viewer selects the glyphs of such a font by CID. In a font that is not
        /// CID-keyed the CID is the glyph ID.
        /// </summary>
        /// <param name="glyphId">The glyph ID.</param>
        public ushort GetCid(ushort glyphId)
        {
            if (!IsCidKeyed || Charset == null || Charset.IsPredefined || glyphId >= Charset.Count)
                return glyphId;
            return Charset.GetValue(glyphId);
        }

        // --- Serialization ---

        internal override void SerializeInternal(FontsBinaryWriter writer, FontSerializationContext context)
        {
            // The charstrings and subroutines are not part of the model, see the class remarks.
            throw new NotSupportedException("The CFF table is not serialized from its model. Its bytes are copied from the font file.");
        }

        internal override void Clear()
        {
            // Not used in current architecture
        }
    }
}
