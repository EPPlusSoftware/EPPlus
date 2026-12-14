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

namespace EPPlus.Fonts.OpenType.Tables.Cff
{
    /// <summary>
    /// The layout of a CFF INDEX: count (Card16), offSize, count + 1 offsets and the object data.
    /// The offsets are 1-based, counted from the byte before the object data. Only the offsets are
    /// read; the objects are read from the font file when they are needed.
    /// </summary>
    internal class CffIndex
    {
        private readonly uint[] _offsets;

        internal CffIndex(long position, int count, byte offSize, long dataStartMinusOne, uint[] offsets)
        {
            Position = position;
            Count = count;
            OffSize = offSize;
            _dataStartMinusOne = dataStartMinusOne;
            _offsets = offsets;
        }

        private readonly long _dataStartMinusOne;

        /// <summary>Absolute position of the INDEX in the font file.</summary>
        internal long Position { get; }

        /// <summary>Number of objects.</summary>
        internal int Count { get; }

        /// <summary>Size of each offset in bytes (1 to 4), or 0 for an empty INDEX.</summary>
        internal byte OffSize { get; }

        /// <summary>Absolute position of object <paramref name="index"/> in the font file.</summary>
        internal long GetObjectPosition(int index)
        {
            return _dataStartMinusOne + _offsets[index];
        }

        /// <summary>Length in bytes of object <paramref name="index"/>.</summary>
        internal int GetObjectLength(int index)
        {
            return (int)(_offsets[index + 1] - _offsets[index]);
        }

        /// <summary>Absolute position of the first byte after the INDEX.</summary>
        internal long End => Count == 0 ? Position + 2 : _dataStartMinusOne + _offsets[Count];
    }
}
