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
  12/04/2026         EPPlus Software AB           Big-endian reads without allocations
 *************************************************************************************************/
using System;
using System.IO;

namespace EPPlus.Fonts.OpenType
{
    internal class FontsBinaryReader : BinaryReader
    {
        public FontsBinaryReader(Stream input) : base(input)
        {
        }

        private long _totalBytesRead;
        private long _readLimit = long.MaxValue;
        private long _readBudget;

        /// <summary>Total number of bytes read through this reader since it was created.</summary>
        internal long TotalBytesRead => _totalBytesRead;

        /// <summary>
        /// Limits how many more bytes may be read until <see cref="ClearReadBudget"/> is called.
        /// Reading past the limit throws <see cref="FontReadBudgetExceededException"/>.
        /// Protects parsers where shared or overlapping offsets would otherwise let a small
        /// malformed table be read over and over.
        /// </summary>
        internal void SetReadBudget(long budget)
        {
            _readBudget = budget;
            _readLimit = _totalBytesRead + budget;
        }

        internal void ClearReadBudget()
        {
            _readLimit = long.MaxValue;
        }

        public override byte[] ReadBytes(int count)
        {
            CheckReadBudget(count);
            var bytes = base.ReadBytes(count);
            _totalBytesRead += bytes.Length;
            return bytes;
        }

        public override byte ReadByte()
        {
            CheckReadBudget(1);
            var b = base.ReadByte();
            _totalBytesRead++;
            return b;
        }

        private void CheckReadBudget(int count)
        {
            if (_totalBytesRead + count > _readLimit)
                throw new FontReadBudgetExceededException(_readBudget);
        }

        /// <summary>Holds the bytes of one big-endian value, so reading a number allocates nothing.</summary>
        private readonly byte[] _valueBuffer = new byte[8];

        /// <summary>
        /// Reads exactly <paramref name="count"/> bytes into the value buffer, with the same read budget
        /// and byte count as <see cref="ReadBytes"/>.
        /// </summary>
        /// <exception cref="EndOfStreamException">Fewer than <paramref name="count"/> bytes remain.</exception>
        private byte[] ReadValueBytes(int count)
        {
            CheckReadBudget(count);
            int read = 0;
            while (read < count)
            {
                int n = BaseStream.Read(_valueBuffer, read, count - read);
                if (n <= 0)
                {
                    _totalBytesRead += read;
                    throw new EndOfStreamException("Unexpected end of font data.");
                }
                read += n;
            }
            _totalBytesRead += count;
            return _valueBuffer;
        }

        internal ushort ReadUInt16BigEndian()
        {
            var b = ReadValueBytes(2);
            return (ushort)((b[0] << 8) | b[1]);
        }

        internal short ReadInt16BigEndian()
        {
            var b = ReadValueBytes(2);
            return (short)((b[0] << 8) | b[1]);
        }

        internal uint ReadUInt24BigEndian()
        {
            var b = ReadValueBytes(3);
            return (uint)((b[0] << 16) | (b[1] << 8) | b[2]);
        }

        internal int ReadInt32BigEndian()
        {
            var b = ReadValueBytes(4);
            return (b[0] << 24) | (b[1] << 16) | (b[2] << 8) | b[3];
        }

        internal uint ReadUInt32BigEndian()
        {
            return unchecked((uint)ReadInt32BigEndian());
        }

        internal long ReadInt64BigEndian()
        {
            var b = ReadValueBytes(8);
            uint high = (uint)((b[0] << 24) | (b[1] << 16) | (b[2] << 8) | b[3]);
            uint low = (uint)((b[4] << 24) | (b[5] << 16) | (b[6] << 8) | b[7]);
            return unchecked((long)(((ulong)high << 32) | low));
        }

        internal ushort[] ReadUInt16ArrayBigEndian(int count)
        {
            var result = new ushort[count];
            for (int i = 0; i < count; i++)
            {
                result[i] = ReadUInt16BigEndian();
            }
            return result;
        }

        internal short[] ReadInt16ArrayBigEndian(int count)
        {
            var result = new short[count];
            for (int i = 0; i < count; i++)
            {
                result[i] = ReadInt16BigEndian();
            }
            return result;
        }

    }

    /// <summary>
    /// Thrown by <see cref="FontsBinaryReader"/> when a parser reads more than its read budget.
    /// </summary>
    internal sealed class FontReadBudgetExceededException : IOException
    {
        internal FontReadBudgetExceededException(long budget)
            : base("Parsing exceeded the read budget of " + budget + " bytes.")
        {
            Budget = budget;
        }

        internal long Budget { get; }
    }
}
