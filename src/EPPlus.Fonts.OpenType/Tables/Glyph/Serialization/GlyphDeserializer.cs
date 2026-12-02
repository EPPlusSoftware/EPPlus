/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  10/07/2025         EPPlus Software AB           EPPlus.Fonts.OpenType 1.0
 *************************************************************************************************/
using System.IO;

namespace EPPlus.Fonts.OpenType.Tables.Glyph.Serialization
{
    internal static class GlyphDeserializer
    {
        /// <param name="reader">Reader positioned at the start of the glyph.</param>
        /// <param name="glyphEnd">Absolute stream position where the glyph's loca range ends.
        /// Reading past it throws <see cref="InvalidDataException"/>.</param>
        public static Glyph Deserialize(FontsBinaryReader reader, long glyphEnd)
        {
            var numberOfContours = reader.ReadInt16BigEndian();
            var xMin = reader.ReadInt16BigEndian();
            var yMin = reader.ReadInt16BigEndian();
            var xMax = reader.ReadInt16BigEndian();
            var yMax = reader.ReadInt16BigEndian();

            var glyph = new Glyph
            {
                Header = new GlyphHeader
                {
                    numberOfContours = numberOfContours,
                    xMin = xMin,
                    yMin = yMin,
                    xMax = xMax,
                    yMax = yMax
                }
            };

            EnsureWithinGlyph(reader, glyphEnd);

            if (numberOfContours > 0)
            {
                glyph.SimpleData = SimpleGlyphDeserializer.Deserialize(reader, numberOfContours, glyphEnd);
            }
            else if (numberOfContours < 0)
            {
                glyph.CompositeData = CompositeGlyphDeserializer.Deserialize(reader, glyphEnd);
            }

            EnsureWithinGlyph(reader, glyphEnd);

            return glyph;
        }

        private static void EnsureWithinGlyph(FontsBinaryReader reader, long glyphEnd)
        {
            if (reader.BaseStream.Position > glyphEnd)
                throw new InvalidDataException("Glyph data extends beyond the glyph's loca range.");
        }
    }
}
