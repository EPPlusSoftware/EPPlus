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
    /// Reads the layout of a CFF INDEX (count, offSize and offsets), see <see cref="CffIndex"/>.
    /// </summary>
    internal class CffIndexDeserializer
    {
        private readonly FontsBinaryReader _reader;
        private readonly long _tableEnd;

        /// <param name="reader">The reader of the font file.</param>
        /// <param name="tableEnd">Absolute position of the end of the CFF table. No INDEX may extend past it.</param>
        public CffIndexDeserializer(FontsBinaryReader reader, long tableEnd)
        {
            _reader = reader;
            _tableEnd = tableEnd;
        }

        public CffIndex Deserialize(long indexOffset)
        {
            int count = ReadCount(indexOffset);
            if (count == 0)
                return new CffIndex(indexOffset, 0, 0, 0, new uint[] { 1 });

            // Card16 count, OffSize offSize, Offset[count + 1]
            long offsetsStart = indexOffset + 3;
            byte offSize = _reader.ReadByte();
            if (offSize < 1 || offSize > 4)
                throw new InvalidDataException(string.Format("CFF INDEX at {0} has the invalid offSize {1}.", indexOffset, offSize));

            long dataStartMinusOne = offsetsStart + (long)(count + 1) * offSize - 1;
            if (dataStartMinusOne >= _tableEnd)
                throw new InvalidDataException(string.Format("CFF INDEX at {0} extends past the end of the table.", indexOffset));

            var offsets = new uint[count + 1];
            for (int i = 0; i <= count; i++)
            {
                uint offset = 0;
                for (int b = 0; b < offSize; b++)
                    offset = (offset << 8) | _reader.ReadByte();
                offsets[i] = offset;
            }

            if (offsets[0] != 1)
                throw new InvalidDataException(string.Format("CFF INDEX at {0} does not start at offset 1.", indexOffset));
            for (int i = 1; i <= count; i++)
            {
                if (offsets[i] < offsets[i - 1])
                    throw new InvalidDataException(string.Format("CFF INDEX at {0} has decreasing offsets.", indexOffset));
            }
            if (dataStartMinusOne + offsets[count] > _tableEnd)
                throw new InvalidDataException(string.Format("CFF INDEX at {0} extends past the end of the table.", indexOffset));

            return new CffIndex(indexOffset, count, offSize, dataStartMinusOne, offsets);
        }

        /// <summary>
        /// Reads only the number of objects in an INDEX, for example the number of glyphs in the
        /// CharStrings INDEX, without reading its offsets.
        /// </summary>
        public int ReadCount(long indexOffset)
        {
            if (indexOffset < 0 || indexOffset + 2 > _tableEnd)
                throw new InvalidDataException(string.Format("CFF INDEX at {0} is outside the table.", indexOffset));

            _reader.BaseStream.Seek(indexOffset, SeekOrigin.Begin);
            return _reader.ReadUInt16BigEndian();
        }
    }
}
