/*************************************************************************************************
 Required Notice: Copyright (C) EPPlus Software AB. 
 This software is licensed under PolyForm Noncommercial License 1.0.0 
 and may only be used for noncommercial purposes 
 https://polyformproject.org/licenses/noncommercial/1.0.0/

 A commercial license to use this software can be purchased at https://epplussoftware.com
*************************************************************************************************
 Date               Author                       Change
*************************************************************************************************
 28/12/2026        EPPlus Software AB           EPPlus v8
*************************************************************************************************/
using System.Collections.Generic;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup.LookupUtils
{
    /// <summary>
    /// The positions of the cells of one type in a row or column, stored as intervals of adjacent cells.
    /// </summary>
    internal class LookupTypePositions
    {
        private List<int> _starts;
        private List<int> _ends;

        /// <summary>
        /// The number of cells that lookups have read and skipped, because they were of another type.
        /// </summary>
        internal long SkippedCells { get; set; }

        internal bool HasPositions => _starts != null;

        internal void Initialize()
        {
            _starts = new List<int>();
            _ends = new List<int>();
        }

        /// <summary>
        /// Adds a position. Positions must be added in ascending order.
        /// </summary>
        internal void Add(int position)
        {
            var last = _ends.Count - 1;
            if (last >= 0 && _ends[last] == position - 1)
            {
                _ends[last] = position;
            }
            else
            {
                _starts.Add(position);
                _ends.Add(position);
            }
        }

        /// <summary>
        /// Returns the first position that is equal to or greater than the supplied position, or <see cref="int.MaxValue"/> if there is none.
        /// </summary>
        internal int GetNext(int position)
        {
            var ix = _ends.BinarySearch(position);
            if (ix < 0) ix = ~ix;
            if (ix == _ends.Count) return int.MaxValue;
            return _starts[ix] > position ? _starts[ix] : position;
        }
    }
}
