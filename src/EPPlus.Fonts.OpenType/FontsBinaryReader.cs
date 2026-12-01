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
using System;
using System.IO;

namespace EPPlus.Fonts.OpenType
{
    internal class FontsBinaryReader : BinaryReader
    {
        public FontsBinaryReader(Stream input) : base(input)
        {
        }


        private string _context;
        private int _numberOfReadBytes = 0;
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


        internal void SetContext(string name)
        {
            _context = name;
            _numberOfReadBytes = 0;
        }

        internal ushort ReadUInt16BigEndian()
        {
            var b = ReadBytes(2);
            return BitConverter.ToUInt16(new byte[] { b[1], b[0] }, 0);
        }
        internal short ReadInt16BigEndian()
        {
            var b = ReadBytes(2);
            return BitConverter.ToInt16(new byte[] { b[1], b[0] }, 0);
        }

        internal uint ReadUInt24BigEndian()
        {
            var b = ReadBytes(3);
            return (uint)((b[0] << 16) | (b[1] << 8) | b[2]);
        }


        internal int ReadInt32BigEndian()
        {
            var b = ReadBytes(4);
            return BitConverter.ToInt32(new byte[] { b[3], b[2], b[1], b[0] }, 0);
        }

        internal uint ReadUInt32BigEndian()
        {
            var b = ReadBytes(4);
            return BitConverter.ToUInt32(new byte[] { b[3], b[2], b[1], b[0] }, 0);
        }

        internal long ReadInt64BigEndian()
        {
            var b = ReadBytes(8);
            return BitConverter.ToInt64(new byte[] { b[7], b[6], b[5], b[4], b[3], b[2], b[1], b[0] }, 0);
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
