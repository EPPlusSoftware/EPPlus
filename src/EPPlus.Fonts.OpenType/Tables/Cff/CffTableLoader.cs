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
using EPPlus.Fonts.OpenType.Tables.Cff.IO;
using System;
using System.IO;
using System.Text;

namespace EPPlus.Fonts.OpenType.Tables.Cff
{
    /// <summary>
    /// Loads the 'CFF ' table: the header, the Name INDEX, the Top DICT, the number of glyphs and
    /// the charset. The String INDEX, the Global Subr INDEX, the charstrings and the Private DICT are
    /// not read, see <see cref="CffTable"/>.
    /// </summary>
    internal class CffTableLoader : TableLoader<CffTable>
    {
        public CffTableLoader(TableLoaderSettings tblSettings) : base(tblSettings, TableNames.Cff)
        {
            _settings = tblSettings;
        }

        private readonly TableLoaderSettings _settings;

        protected override CffTable LoadInternal()
        {
            try
            {
                return LoadCffTable();
            }
            catch (Exception ex) when (ex is InvalidDataException || ex is EndOfStreamException)
            {
                // The outlines are drawn by the viewer of the embedded font, not from this model,
                // so the font can still be used.
                _settings.AddLoadWarning(string.Format(
                    "The CFF table was ignored: {0} The font may be malformed; glyph IDs are used as CIDs.",
                    ex.Message));
                return null;
            }
        }

        private CffTable LoadCffTable()
        {
            long tableStart = _offset;
            long tableEnd = (long)_offset + _length;
            if (_length < 4)
                throw new InvalidDataException("The CFF table is shorter than its header.");

            _reader.BaseStream.Position = tableStart;

            // Header: Card8 major, Card8 minor, Card8 hdrSize, OffSize offSize
            var table = new CffTable
            {
                MajorVersion = _reader.ReadByte(),
                MinorVersion = _reader.ReadByte(),
                HeaderSize = _reader.ReadByte(),
                OffSize = _reader.ReadByte()
            };

            if (table.MajorVersion != 1)
                throw new InvalidDataException(string.Format("CFF major version {0} is not supported.", table.MajorVersion));

            var indexDeserializer = new CffIndexDeserializer(_reader, tableEnd);

            // Name INDEX
            var nameIndex = indexDeserializer.Deserialize(tableStart + table.HeaderSize);
            table.FontCount = nameIndex.Count;
            if (nameIndex.Count > 0)
                table.FontName = ReadString(nameIndex.GetObjectPosition(0), nameIndex.GetObjectLength(0));

            // Top DICT INDEX. A CFF table in an OpenType font holds one font, so one Top DICT.
            var topDictIndex = indexDeserializer.Deserialize(nameIndex.End);
            if (topDictIndex.Count == 0)
                throw new InvalidDataException("The CFF table has no Top DICT.");
            var entries = new CffDictDeserializer(_reader).Deserialize(topDictIndex.GetObjectPosition(0), topDictIndex.GetObjectLength(0));
            table.TopDict = new CffTopDict(entries);

            // The offsets in the Top DICT are relative to the start of the table.
            if (table.TopDict.CharStringsOffset <= 0)
                throw new InvalidDataException("The CFF Top DICT has no CharStrings offset.");
            table.GlyphCount = indexDeserializer.ReadCount(tableStart + table.TopDict.CharStringsOffset);

            table.Charset = new CffCharsetDeserializer(_reader, tableEnd)
                .Deserialize(tableStart, table.TopDict.CharsetOffset, table.GlyphCount);

            return table;
        }

        private string ReadString(long position, int length)
        {
            _reader.BaseStream.Seek(position, SeekOrigin.Begin);
            var bytes = _reader.ReadBytes(length);
            return Encoding.ASCII.GetString(bytes);
        }
    }
}
