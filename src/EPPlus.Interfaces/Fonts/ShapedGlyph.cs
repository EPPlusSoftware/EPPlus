/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  01/15/2025         EPPlus Software AB           Initial implementation
  01/24/2026         EPPlus Software AB           Optimized to struct (79% memory reduction)
  01/31/2026         EPPlus Software AB           Added BaseAdvance for kerning optimization
  12/04/2026         EPPlus Software AB           Struct instead of class, FontId is a field
 *************************************************************************************************/
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace OfficeOpenXml.Interfaces.Fonts
{
    /// <summary>
    /// Represents a shaped glyph with positioning information.
    /// All measurements are in font units (not PDF points or pixels).
    /// </summary>
    /// <remarks>
    /// A 16 byte value type, so an array of shaped glyphs is one allocation instead of one object
    /// per glyph. Because it is a value type, reading an element from a list or array gives a copy:
    /// to change a glyph, change the copy and assign it back
    /// (<c>var g = glyphs[i]; g.XAdvance += kern; glyphs[i] = g;</c>). Array elements can also be
    /// changed in place (<c>array[i].XAdvance += kern;</c>).
    /// <c>new ShapedGlyph()</c> sets <see cref="CharCount"/> to 1, but <c>default(ShapedGlyph)</c>
    /// and the elements of a new array have every field set to 0.
    /// </remarks>
    [DebuggerDisplay("GlyphId: {GlyphId}, XAdvance: {XAdvance}, BaseAdvance: {BaseAdvance}, CharCount: {CharCount}")]
    [StructLayout(LayoutKind.Sequential)]
    public struct ShapedGlyph
    {
        /// <summary>
        /// The glyph ID in the font.
        /// Range: 0-65,535 (ushort is sufficient for all fonts).
        /// </summary>
        public ushort GlyphId;

        /// <summary>
        /// Horizontal advance width in font units INCLUDING kerning/positioning adjustments.
        /// This is the actual advance to use for layout.
        /// Signed to support negative kerning (rare but possible).
        /// Range: -32,768 to +32,767 (sufficient for all practical fonts).
        /// </summary>
        public short XAdvance;

        /// <summary>
        /// Original horizontal advance width from hmtx table (BEFORE kerning).
        /// Used to calculate kerning: Kerning = XAdvance - BaseAdvance
        /// This allows PDF rendering to write kerning adjustments without looking up hmtx.
        /// Range: -32,768 to +32,767 (sufficient for all practical fonts).
        /// </summary>
        public short BaseAdvance;

        /// <summary>
        /// Vertical advance height in font units.
        /// Typically 0 for horizontal text.
        /// Signed to support vertical text layouts.
        /// </summary>
        public short YAdvance;

        /// <summary>
        /// Horizontal offset adjustment in font units.
        /// Used for positioning marks, subscripts, superscripts.
        /// Must be signed as offsets can be negative.
        /// </summary>
        public short XOffset;

        /// <summary>
        /// Vertical offset adjustment in font units.
        /// Used for positioning marks, subscripts, superscripts.
        /// Must be signed as offsets can be negative.
        /// </summary>
        public short YOffset;

        /// <summary>
        /// Index of the original character(s) that produced this glyph.
        /// Used for text selection and editing.
        /// For ligatures, this points to the first character.
        /// Range: 0-65,535 characters per string (ushort is sufficient).
        /// </summary>
        public ushort ClusterIndex;

        /// <summary>
        /// Number of characters consumed by this glyph.
        /// 1 for normal glyphs, 2+ for ligatures (e.g., "fi" → 1 glyph, 2 chars).
        /// Range: 0-255 characters per ligature (byte is more than sufficient).
        /// </summary>
        public byte CharCount;

        /// <summary>
        /// Index of the font the glyph comes from: 0 = primary, 1+ = fallbacks.
        /// </summary>
        public byte FontId;

        // Total size: 16 bytes.

        /// <summary>
        /// Gets the kerning adjustment applied to this glyph.
        /// Positive = glyphs moved apart, Negative = glyphs moved closer.
        /// </summary>
        public short Kerning => (short)(XAdvance - BaseAdvance);

        /// <summary>
        /// Creates a new shaped glyph with specified glyph ID and advance width.
        /// Other fields are initialized to default values.
        /// </summary>
        public ShapedGlyph(ushort glyphId, int xAdvance)
        {
            GlyphId = glyphId;
            XAdvance = (short)xAdvance;
            BaseAdvance = (short)xAdvance;  // Initially same
            YAdvance = 0;
            XOffset = 0;
            YOffset = 0;
            ClusterIndex = 0;
            CharCount = 1;
            FontId = 0;
        }

        /// <summary>
        /// Creates a new shaped glyph with base and adjusted advance widths.
        /// </summary>
        public ShapedGlyph(ushort glyphId, short baseAdvance, short xAdvance,
                          ushort clusterIndex, byte charCount)
        {
            GlyphId = glyphId;
            BaseAdvance = baseAdvance;
            XAdvance = xAdvance;
            YAdvance = 0;
            XOffset = 0;
            YOffset = 0;
            ClusterIndex = clusterIndex;
            CharCount = charCount;
            FontId = 0;
        }

        /// <summary>
        /// Creates a new shaped glyph with all fields specified.
        /// </summary>
        public ShapedGlyph(ushort glyphId, short baseAdvance, short xAdvance, short yAdvance,
                          short xOffset, short yOffset, ushort clusterIndex, byte charCount)
        {
            GlyphId = glyphId;
            BaseAdvance = baseAdvance;
            XAdvance = xAdvance;
            YAdvance = yAdvance;
            XOffset = xOffset;
            YOffset = yOffset;
            ClusterIndex = clusterIndex;
            CharCount = charCount;
            FontId = 0;
        }

        /// <summary>
        /// Creates a new shaped glyph with default values.
        /// </summary>
        public ShapedGlyph()
        {
            CharCount = 1;  // Default to single character
        }
    }
}