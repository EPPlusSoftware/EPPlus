/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/29/2026         EPPlus Software AB       Initial release EPPlus 8
 *************************************************************************************************/
using OfficeOpenXml.FormulaParsing.Ranges;
using System;
using System.Collections.Generic;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions
{
    /// <summary>
    /// The part of a range that is within the dimension of the worksheet, relative to the first cell of the range.
    /// </summary>
    internal struct UsedArea
    {
        private readonly int _fromRow, _fromCol, _toRow, _toCol, _rows, _cols;
        private readonly bool _isExternal;

        public UsedArea(IRangeInfo range)
        {
            _isExternal = range is EpplusExcelExternalRangeInfo;
            if (range == null)
            {
                _fromRow = _fromCol = _toRow = _toCol = 0;
                _rows = _cols = 1;
                return;
            }
            _rows = range.Size.NumberOfRows;
            _cols = range.Size.NumberOfCols;
            var address = range.Address;
            if (range.IsInMemoryRange || _isExternal || range.Worksheet == null)
            {
                var used = range.GetAddressDimensionAdjusted(0);
                _fromRow = used.FromRow - address.FromRow;
                _fromCol = used.FromCol - address.FromCol;
                _toRow = used.ToRow - address.FromRow;
                _toCol = used.ToCol - address.FromCol;
                return;
            }

            // Dimension creates a new object for each call.
            var dimension = range.Worksheet.Dimension;
            if (dimension == null)
            {
                _fromRow = _fromCol = 0;
                _toRow = _toCol = -1;
                return;
            }
            _fromRow = Math.Max(dimension._fromRow - address.FromRow, 0);
            _fromCol = Math.Max(dimension._fromCol - address.FromCol, 0);
            _toRow = Math.Min(dimension._toRow, address.ToRow) - address.FromRow;
            _toCol = Math.Min(dimension._toCol, address.ToCol) - address.FromCol;
        }

        public bool IsEmpty => _fromRow > _toRow || _fromCol > _toCol;

        public int NumberOfCells => IsEmpty ? 0 : (_toRow - _fromRow + 1) * (_toCol - _fromCol + 1);

        /// <summary>
        /// The number of cells in the range, including the cells outside the dimension.
        /// </summary>
        public double NumberOfCellsInRange => (double)_rows * _cols;

        /// <summary>
        /// True if the positions can be compared with the positions in the other area.
        /// </summary>
        public bool HasSameSize(UsedArea other)
        {
            return _rows == other._rows && _cols == other._cols && !_isExternal && !other._isExternal;
        }

        public bool IsSame(UsedArea other)
        {
            return _fromRow == other._fromRow && _fromCol == other._fromCol && _toRow == other._toRow && _toCol == other._toCol;
        }

        /// <summary>
        /// Returns the index in this area for an index in another area, or -1 if the position is outside this area.
        /// </summary>
        public int GetIndex(int index, UsedArea other)
        {
            var otherCols = other._toCol - other._fromCol + 1;
            var row = index / otherCols + other._fromRow;
            var col = index % otherCols + other._fromCol;
            if (row < _fromRow || row > _toRow || col < _fromCol || col > _toCol) return -1;
            return (row - _fromRow) * (_toCol - _fromCol + 1) + col - _fromCol;
        }
    }

    /// <summary>
    /// The indexes in the used area of a range that match a criteria, in ascending order.
    /// </summary>
    internal class CriteriaMatches : List<int>
    {
        public CriteriaMatches(UsedArea area, bool matchesBlankCells)
        {
            Area = area;
            MatchesBlankCells = matchesBlankCells;
        }

        public UsedArea Area { get; }

        /// <summary>
        /// If true, the cells in the range that are outside the used area also match.
        /// </summary>
        public bool MatchesBlankCells { get; }

        /// <summary>
        /// Returns the indexes in <paramref name="target"/> with a matching position.
        /// </summary>
        public List<int> GetIndexes(UsedArea target)
        {
            if (!Area.HasSameSize(target) || Area.IsSame(target)) return this;

            var result = new List<int>(MatchesBlankCells ? target.NumberOfCells : Count);
            if (MatchesBlankCells)
            {
                var ix = 0;
                var numberOfCells = target.NumberOfCells;
                for (var i = 0; i < numberOfCells; i++)
                {
                    if (IsMatch(Area.GetIndex(i, target), ref ix)) result.Add(i);
                }
            }
            else
            {
                foreach (var index in this)
                {
                    var i = target.GetIndex(index, Area);
                    if (i >= 0) result.Add(i);
                }
            }
            return result;
        }

        /// <summary>
        /// Returns the <paramref name="indexes"/> in <paramref name="target"/> with a matching position.
        /// </summary>
        public List<int> Filter(List<int> indexes, UsedArea target)
        {
            var useIndex = !Area.HasSameSize(target) || Area.IsSame(target);
            if (!useIndex && MatchesBlankCells && Area.IsEmpty) return indexes;

            var result = new List<int>(MatchesBlankCells && !useIndex ? indexes.Count : Math.Min(indexes.Count, Count));
            var ix = 0;
            foreach (var index in indexes)
            {
                if (IsMatch(useIndex ? index : Area.GetIndex(index, target), ref ix)) result.Add(index);
            }
            return result;
        }

        /// <summary>
        /// Returns the indexes in the used area that don't match.
        /// </summary>
        public List<int> GetNonMatchingIndexes()
        {
            var numberOfCells = Area.NumberOfCells;
            var result = new List<int>(numberOfCells - Count);
            var ix = 0;
            for (var i = 0; i < numberOfCells; i++)
            {
                if (ix < Count && this[ix] == i) ix++;
                else result.Add(i);
            }
            return result;
        }

        private bool IsMatch(int index, ref int ix)
        {
            if (index < 0) return MatchesBlankCells;
            while (ix < Count && this[ix] < index) ix++;
            return ix < Count && this[ix] == index;
        }
    }
}
