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
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace EPPlus.Fonts.OpenType.Tables.Cff.IO
{
    /// <summary>
    /// Reads a CFF DICT (Top DICT, Private DICT or Font DICT): a sequence of operands followed by
    /// an operator. The result maps each operator to its operands. A two-byte operator 12 x is keyed
    /// as 1200 + x.
    /// </summary>
    internal class CffDictDeserializer
    {
        internal const int EscapeOperator = 12;
        internal const int EscapedOperatorBase = 1200;

        private readonly FontsBinaryReader _reader;

        public CffDictDeserializer(FontsBinaryReader reader)
        {
            _reader = reader;
        }

        public Dictionary<int, double[]> Deserialize(long dictOffset, int length)
        {
            _reader.BaseStream.Seek(dictOffset, SeekOrigin.Begin);
            byte[] data = _reader.ReadBytes(length);
            if (data.Length != length)
                throw new EndOfStreamException("The CFF DICT extends past the end of the font file.");

            var entries = new Dictionary<int, double[]>();
            var operands = new List<double>();
            int position = 0;
            while (position < data.Length)
            {
                int b0 = data[position];
                if (b0 <= 21)
                {
                    // Operator
                    int op = b0;
                    position++;
                    if (b0 == EscapeOperator)
                    {
                        if (position >= data.Length)
                            throw new InvalidDataException("The CFF DICT ends inside a two-byte operator.");
                        op = EscapedOperatorBase + data[position++];
                    }
                    entries[op] = operands.ToArray();
                    operands.Clear();
                }
                else if (b0 == 28)
                {
                    // Integer: 16 bits
                    Require(data, position, 3);
                    operands.Add((short)((data[position + 1] << 8) | data[position + 2]));
                    position += 3;
                }
                else if (b0 == 29)
                {
                    // Integer: 32 bits
                    Require(data, position, 5);
                    operands.Add((data[position + 1] << 24) | (data[position + 2] << 16) | (data[position + 3] << 8) | data[position + 4]);
                    position += 5;
                }
                else if (b0 == 30)
                {
                    operands.Add(ReadReal(data, ref position));
                }
                else if (b0 >= 32 && b0 <= 246)
                {
                    operands.Add(b0 - 139);
                    position++;
                }
                else if (b0 >= 247 && b0 <= 250)
                {
                    Require(data, position, 2);
                    operands.Add((b0 - 247) * 256 + data[position + 1] + 108);
                    position += 2;
                }
                else if (b0 >= 251 && b0 <= 254)
                {
                    Require(data, position, 2);
                    operands.Add(-(b0 - 251) * 256 - data[position + 1] - 108);
                    position += 2;
                }
                else
                {
                    throw new InvalidDataException(string.Format("The CFF DICT contains the reserved byte {0}.", b0));
                }
            }
            return entries;
        }

        // A real number: 30 followed by nibbles up to and including the end nibble 0xf.
        // 0-9 digits, a '.', b 'E', c 'E-', e '-'.
        private static double ReadReal(byte[] data, ref int position)
        {
            position++;
            var sb = new StringBuilder();
            while (true)
            {
                if (position >= data.Length)
                    throw new InvalidDataException("The CFF DICT ends inside a real number.");
                int b = data[position++];
                for (int shift = 4; shift >= 0; shift -= 4)
                {
                    int nibble = (b >> shift) & 0x0f;
                    if (nibble == 0x0f)
                    {
                        double value;
                        if (sb.Length == 0)
                            return 0;
                        if (!double.TryParse(sb.ToString(), NumberStyles.Float, CultureInfo.InvariantCulture, out value))
                            throw new InvalidDataException("The CFF DICT contains an invalid real number.");
                        return value;
                    }
                    if (nibble <= 9) sb.Append((char)('0' + nibble));
                    else if (nibble == 0x0a) sb.Append('.');
                    else if (nibble == 0x0b) sb.Append('E');
                    else if (nibble == 0x0c) sb.Append("E-");
                    else if (nibble == 0x0e) sb.Append('-');
                    else throw new InvalidDataException("The CFF DICT contains an invalid real number.");
                }
            }
        }

        private static void Require(byte[] data, int position, int count)
        {
            if (position + count > data.Length)
                throw new InvalidDataException("The CFF DICT ends inside an operand.");
        }
    }
}
