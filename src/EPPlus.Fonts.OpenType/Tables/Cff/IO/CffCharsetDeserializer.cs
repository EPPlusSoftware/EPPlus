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
using System.IO;

namespace EPPlus.Fonts.OpenType.Tables.Cff.IO
{
    /// <summary>
    /// Reads the charset of a CFF font, see <see cref="CffCharset"/>.
    /// </summary>
    internal class CffCharsetDeserializer
    {
        private readonly FontsBinaryReader _reader;
        private readonly long _tableEnd;

        /// <param name="reader">The reader of the font file.</param>
        /// <param name="tableEnd">Absolute position of the end of the CFF table.</param>
        public CffCharsetDeserializer(FontsBinaryReader reader, long tableEnd)
        {
            _reader = reader;
            _tableEnd = tableEnd;
        }

        /// <param name="tableStart">Absolute position of the CFF table.</param>
        /// <param name="charsetOffset">The charset offset from the Top DICT. 0, 1 and 2 select a predefined charset.</param>
        /// <param name="glyphCount">The number of glyphs (entries in the CharStrings INDEX).</param>
        public CffCharset Deserialize(long tableStart, int charsetOffset, int glyphCount)
        {
            if (charsetOffset <= CffCharset.PredefinedExpertSubset)
                return CffCharset.CreatePredefined(charsetOffset);

            long position = tableStart + charsetOffset;
            if (position >= _tableEnd)
                throw new InvalidDataException("The CFF charset is outside the table.");

            _reader.BaseStream.Seek(position, SeekOrigin.Begin);
            byte format = _reader.ReadByte();
            position++;

            // Glyph 0 (.notdef) is not in the charset.
            var values = new ushort[glyphCount];
            int gid = 1;
            switch (format)
            {
                case 0:
                    // One value per glyph.
                    Require(position, 2L * (glyphCount - 1));
                    while (gid < glyphCount)
                        values[gid++] = _reader.ReadUInt16BigEndian();
                    break;
                case 1:
                case 2:
                    // Ranges: the first value, then the number of glyphs left in the range, as a
                    // Card8 (format 1) or a Card16 (format 2). Each range covers at least one glyph.
                    int rangeSize = format == 1 ? 3 : 4;
                    while (gid < glyphCount)
                    {
                        Require(position, rangeSize);
                        int first = _reader.ReadUInt16BigEndian();
                        int left = format == 1 ? _reader.ReadByte() : _reader.ReadUInt16BigEndian();
                        position += rangeSize;
                        for (int i = 0; i <= left && gid < glyphCount; i++)
                        {
                            int value = first + i;
                            if (value > ushort.MaxValue)
                                throw new InvalidDataException("A CFF charset range exceeds 65535.");
                            values[gid++] = (ushort)value;
                        }
                    }
                    break;
                default:
                    throw new InvalidDataException(string.Format("Unsupported CFF charset format: {0}", format));
            }

            return CffCharset.Create(format, values);
        }

        private void Require(long position, long count)
        {
            if (position + count > _tableEnd)
                throw new InvalidDataException("The CFF charset extends past the end of the table.");
        }
    }
}
