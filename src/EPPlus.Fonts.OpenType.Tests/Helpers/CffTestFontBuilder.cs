/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/09/2026         EPPlus Software AB           Test fonts with a crafted CFF table
 *************************************************************************************************/
using System;
using System.Collections.Generic;
using System.Text;

namespace EPPlus.Fonts.OpenType.Tests
{
    /// <summary>
    /// Builds test fonts whose CFF table is replaced by a crafted one, appended to the end of the
    /// font file. No CID-keyed font is part of the test fonts (Noto Sans CJK and Source Han Sans
    /// are 16 MB), so CID-keyed CFF data is built here.
    /// <para>
    /// The crafted table has a header, a Name INDEX, a Top DICT with ROS (when CID-keyed), charset
    /// and CharStrings, empty String and Global Subr INDEXes, the charset and a CharStrings INDEX
    /// with one endchar per glyph.
    /// </para>
    /// </summary>
    internal static class CffTestFontBuilder
    {
        /// <summary>
        /// Returns a copy of <paramref name="font"/> whose CFF table is <paramref name="cff"/>,
        /// appended to the end of the file.
        /// </summary>
        internal static byte[] ReplaceCff(byte[] font, byte[] cff)
        {
            int position = (font.Length + 3) & ~3;
            var bytes = new byte[position + cff.Length];
            Array.Copy(font, bytes, font.Length);
            Array.Copy(cff, 0, bytes, position, cff.Length);

            int record = GsubTestFontBuilder.RecordPosition(bytes, "CFF ");
            WriteUInt32(bytes, record + 8, (uint)position);
            WriteUInt32(bytes, record + 12, (uint)cff.Length);
            return bytes;
        }

        /// <summary>
        /// Builds a CFF table with <paramref name="glyphCount"/> glyphs and the given charset.
        /// </summary>
        internal static byte[] BuildCff(bool cidKeyed, byte[] charset, int glyphCount, string fontName = "Test")
        {
            var header = new byte[] { 1, 0, 4, 1 };
            var nameIndex = Index(new[] { Encoding.ASCII.GetBytes(fontName) });
            var emptyIndex = new byte[] { 0, 0 };

            // The Top DICT has a fixed length: the offsets are written as 5-byte integers.
            int topDictLength = (cidKeyed ? 5 : 0) + 6 + 6;
            int topIndexLength = 2 + 1 + 2 + topDictLength;
            int charsetOffset = header.Length + nameIndex.Length + topIndexLength + emptyIndex.Length * 2;
            int charStringsOffset = charsetOffset + charset.Length;

            var topDict = new List<byte>();
            if (cidKeyed)
            {
                // ROS: Registry SID, Ordering SID, Supplement, operator 12 30.
                topDict.AddRange(new byte[] { 139, 139, 139, 12, 30 });
            }
            AddInt32Operand(topDict, charsetOffset);
            topDict.Add(15);
            AddInt32Operand(topDict, charStringsOffset);
            topDict.Add(17);

            var charStrings = new byte[glyphCount][];
            for (int i = 0; i < glyphCount; i++)
                charStrings[i] = new byte[] { 14 }; // endchar

            var cff = new List<byte>();
            cff.AddRange(header);
            cff.AddRange(nameIndex);
            cff.AddRange(Index(new[] { topDict.ToArray() }));
            cff.AddRange(emptyIndex); // String INDEX
            cff.AddRange(emptyIndex); // Global Subr INDEX
            Assert.AreEqual(charsetOffset, cff.Count);
            cff.AddRange(charset);
            Assert.AreEqual(charStringsOffset, cff.Count);
            cff.AddRange(Index(charStrings));
            return cff.ToArray();
        }

        /// <summary>Charset format 0: one CID or string ID per glyph, from glyph 1.</summary>
        internal static byte[] CharsetFormat0(params int[] values)
        {
            var bytes = new List<byte> { 0 };
            foreach (var value in values)
                AddUInt16(bytes, value);
            return bytes.ToArray();
        }

        /// <summary>Charset format 1: ranges of { first value, glyphs left } with a Card8 count.</summary>
        internal static byte[] CharsetFormat1(params int[][] ranges)
        {
            var bytes = new List<byte> { 1 };
            foreach (var range in ranges)
            {
                AddUInt16(bytes, range[0]);
                bytes.Add((byte)range[1]);
            }
            return bytes.ToArray();
        }

        /// <summary>Charset format 2: ranges of { first value, glyphs left } with a Card16 count.</summary>
        internal static byte[] CharsetFormat2(params int[][] ranges)
        {
            var bytes = new List<byte> { 2 };
            foreach (var range in ranges)
            {
                AddUInt16(bytes, range[0]);
                AddUInt16(bytes, range[1]);
            }
            return bytes.ToArray();
        }

        private static byte[] Index(byte[][] items)
        {
            int dataLength = 0;
            foreach (var item in items)
                dataLength += item.Length;
            int offSize = dataLength + 1 > 255 ? 2 : 1;

            var bytes = new List<byte>();
            AddUInt16(bytes, items.Length);
            bytes.Add((byte)offSize);
            int offset = 1;
            for (int i = 0; i <= items.Length; i++)
            {
                if (offSize == 2)
                    AddUInt16(bytes, offset);
                else
                    bytes.Add((byte)offset);
                if (i < items.Length)
                    offset += items[i].Length;
            }
            foreach (var item in items)
                bytes.AddRange(item);
            return bytes.ToArray();
        }

        private static void AddInt32Operand(List<byte> bytes, int value)
        {
            bytes.Add(29);
            bytes.Add((byte)(value >> 24));
            bytes.Add((byte)(value >> 16));
            bytes.Add((byte)(value >> 8));
            bytes.Add((byte)value);
        }

        private static void AddUInt16(List<byte> bytes, int value)
        {
            bytes.Add((byte)(value >> 8));
            bytes.Add((byte)value);
        }

        private static void WriteUInt32(byte[] b, int pos, uint v)
        {
            b[pos] = (byte)(v >> 24);
            b[pos + 1] = (byte)(v >> 16);
            b[pos + 2] = (byte)(v >> 8);
            b[pos + 3] = (byte)v;
        }
    }
}
