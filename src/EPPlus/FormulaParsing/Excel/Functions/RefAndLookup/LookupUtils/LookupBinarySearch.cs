/*************************************************************************************************
 Required Notice: Copyright (C) EPPlus Software AB. 
 This software is licensed under PolyForm Noncommercial License 1.0.0 
 and may only be used for noncommercial purposes 
 https://polyformproject.org/licenses/noncommercial/1.0.0/

 A commercial license to use this software can be purchased at https://epplussoftware.com
*************************************************************************************************
 Date               Author                       Change
*************************************************************************************************
 22/3/2023         EPPlus Software AB           EPPlus v7
*************************************************************************************************/

using OfficeOpenXml.FormulaParsing.Ranges;
using OfficeOpenXml.Utils.Compare;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup.LookupUtils
{
    internal static class LookupBinarySearch
    {
        private static int SearchAsc(object s, IRangeInfo lookupRange, IComparer<object> comparer, LookupRangeDirection? direction = null)
        {
            var valueSubRange = lookupRange.GetRangeInfoByValue();
            var subrangeAdjustment = valueSubRange.Address.FromRow > 0 ? (valueSubRange.Address.FromRow - lookupRange.Address.FromRow) : 0;

            var searchRange = LookupRangeReader.GetLookupRange(valueSubRange, ref direction);

            var nRows = direction == LookupRangeDirection.Vertical ? searchRange.Count : 1;
            var nCols = direction == LookupRangeDirection.Horizontal ? searchRange.Count : 1;

            if (nRows == 0 && nCols == 0) return -1;
            int low = 0, high = nCols > nRows ? nCols - 1 : nRows - 1, mid;

            if (direction.HasValue)
            {
                high = direction.Value == LookupRangeDirection.Vertical ? nRows : nCols;
                high = high - 1;
            }

            while (low <= high)
            {
                mid = low + high >> 1;

                var searchRangeCell = searchRange[mid];
                var result = comparer.Compare(s, searchRangeCell.Value);
                if (result < 0)
                {
                    if (mid == 0 && high > 0) //First item can be a header, so check the next item for equality as Excel does..
                    {
                        searchRangeCell = searchRange[mid + 1];
                        result = comparer.Compare(s, searchRangeCell.Value);
                        if (result == 0) return 1;
                    }
                    high = mid - 1;
                }
                else if (result > 0)
                {
                    low = mid + 1;
                }
                else
                {
                    return subrangeAdjustment + searchRangeCell.Index;
                }
            }
            if (low < 1)
            {
                return ~(low + subrangeAdjustment);
            }
            return ~(searchRange[low - 1].Index + subrangeAdjustment + 1);
        }

        private static int SearchDesc(object s, IRangeInfo lookupRange, IComparer<object> comparer)
        {
            var nRows = lookupRange.Size.NumberOfRows;
            var nCols = lookupRange.Size.NumberOfCols;
            if (nRows == 0 && nCols == 0) return -1;
            int low = 0, high = nRows > nCols ? nRows : nCols, mid;

            while (high >= low)
            {
                mid = high + low >> 1;

                var col = nRows > nCols ? 0 : mid;
                var row = nRows > nCols ? mid : 0;
                var val = lookupRange.GetOffset(row, col);

                var result = comparer.Compare(s, val);

                if (result < 0)
                    low = mid + 1;

                else if (result > 0)
                    high = mid - 1;

                else
                    return mid;
            }
            return ~low;
        }

        internal static int SearchAsc(object s, LookupSearchItem[] items, IComparer<object> comparer)
        {
            if (items.Length == 0) return -1;
            int low = 0, high = items.Length - 1, mid;

            while (low <= high)
            {
                mid = low + high >> 1;

                var result = comparer.Compare(s, items[mid].Value);

                if (result < 0)
                    high = mid - 1;

                else if (result > 0)
                    low = mid + 1;

                else
                    return mid;
            }
            return ~low;
        }

        internal static int SearchDesc(object s, LookupSearchItem[] items, IComparer<object> comparer)
        {
            if (items.Length == 0) return -1;
            int low = 0, high = items.Length - 1, mid;

            while (high >= low)
            {
                mid = high + low >> 1;

                var result = comparer.Compare(s, items[mid].Value);

                if (result < 0)
                    low = mid + 1;

                else if (result > 0)
                    high = mid - 1;

                else
                    return mid;
            }
            return ~low;
        }

        internal static int BinarySearch(object lookupValue, IRangeInfo lookupRange, bool asc, IComparer<object> comparer, LookupRangeDirection? direction = null)
        {
            return asc ? SearchAsc(lookupValue, lookupRange, comparer, direction) : SearchDesc(lookupValue, lookupRange, comparer);
        }

        private enum LookupValueType
        {
            Blank,
            Number,
            Text,
            Logical,
            Error
        }

        private const int MinSkippedCellsToCache = 64;

        private static LookupValueType GetValueType(object value)
        {
            if (value == null) return LookupValueType.Blank;
            if (value is bool) return LookupValueType.Logical;
            if (value is ExcelErrorValue) return LookupValueType.Error;
            if (value is string || value is char) return LookupValueType.Text;
            return ConvertUtil.IsNumericOrDate(value) ? LookupValueType.Number : LookupValueType.Text;
        }

        /// <summary>
        /// Approximate match used by VLOOKUP, HLOOKUP, LOOKUP and MATCH. Like Excel, the search only compares the
        /// lookup value with cells of the same type. All cells keep their positions, since they decide which cells
        /// the search compares with.
        /// </summary>
        /// <returns>The zero-based position in the range, or -1 if there is no match.</returns>
        internal static int SearchApproximate(object lookupValue, IRangeInfo lookupRange, bool ascending, ParsingContext context, LookupRangeDirection? searchDirection = null)
        {
            var type = GetValueType(lookupValue);
            if (type == LookupValueType.Blank || type == LookupValueType.Error) return -1;
            if (!lookupRange.IsInMemoryRange && lookupRange.IsEmpty) return -1;

            var direction = searchDirection ?? (lookupRange.Size.NumberOfRows >= lookupRange.Size.NumberOfCols ? LookupRangeDirection.Vertical : LookupRangeDirection.Horizontal);
            var high = (direction == LookupRangeDirection.Vertical ? lookupRange.Size.NumberOfRows : lookupRange.Size.NumberOfCols) - 1;
            var low = 0;
            var match = -1;

            // No cell after this position has the same type as the lookup value.
            var lastOfType = high;
            if (!lookupRange.IsInMemoryRange && TryGetLastValueOffset(lookupRange, direction, out var lastValueOffset) && lastValueOffset < high)
            {
                lastOfType = lastValueOffset;
            }
            var cache = lookupRange is RangeInfo && lookupRange.Address.ExternalReferenceIx < 1 ? context.RangeCriteriaCache : null;
            var isCacheRead = false;
            var skippedCells = 0;

            while (low <= high)
            {
                var mid = low + (high - low) / 2;
                var position = mid;
                object cellValue = null;
                while (position <= high && position <= lastOfType)
                {
                    cellValue = GetCellValue(lookupRange, position, direction);
                    if (GetValueType(cellValue) == type) break;
                    if (!isCacheRead && cache != null)
                    {
                        isCacheRead = true;
                        lastOfType = Math.Min(lastOfType, cache.GetLastPosition(lookupRange.Address, (int)type) ?? lastOfType);
                    }
                    position++;
                    skippedCells++;
                }
                if (position > lastOfType && mid <= lastOfType)
                {
                    lastOfType = mid - 1;
                }
                if (position > high || position > lastOfType)
                {
                    high = mid - 1;
                    continue;
                }

                var result = ComparerUtil.CompareObjects(lookupValue, cellValue);
                if (result == 0)
                {
                    match = GetOutermostEqual(lookupValue, lookupRange, position, ascending ? 1 : -1, ascending ? high : 0, type, direction);
                    break;
                }
                if (result > 0 == ascending)
                {
                    match = position;
                    low = position + 1;
                }
                else
                {
                    high = mid - 1;
                }
            }

            if (cache != null && skippedCells >= MinSkippedCellsToCache)
            {
                cache.SetLastPosition(lookupRange.Address, (int)type, lastOfType);
            }
            return match;
        }

        private static int GetOutermostEqual(object lookupValue, IRangeInfo lookupRange, int position, int step, int end, LookupValueType type, LookupRangeDirection direction)
        {
            while (position != end)
            {
                var next = GetCellValue(lookupRange, position + step, direction);
                if (GetValueType(next) != type || ComparerUtil.CompareObjects(lookupValue, next) != 0) break;
                position += step;
            }
            return position;
        }

        private static object GetCellValue(IRangeInfo lookupRange, int offset, LookupRangeDirection direction)
        {
            return direction == LookupRangeDirection.Vertical
                ? lookupRange.GetOffset(offset, 0)
                : lookupRange.GetOffset(0, offset);
        }

        /// <summary>
        /// Gets the offset (relative to the top-left of the range) of the last
        /// non-empty cell along the search direction. Uses
        /// <see cref="IRangeInfo.GetRangeInfoByValue"/>, which locates the value edges
        /// through the cell store rather than scanning each cell, so this is safe for
        /// whole-column/row references. Returns false if the range contains no values.
        /// </summary>
        private static bool TryGetLastValueOffset(IRangeInfo lookupRange, LookupRangeDirection direction, out int lastValueOffset)
        {
            lastValueOffset = -1;

            var valueSubRange = lookupRange.GetRangeInfoByValue();
            if (valueSubRange == null) return false;

            var valueAddress = valueSubRange.Address;
            var rangeAddress = lookupRange.Address;
            if (valueAddress == null || rangeAddress == null) return false;
            if (valueAddress.FromRow < 0 || valueAddress.FromCol < 0) return false;

            if (direction == LookupRangeDirection.Vertical)
            {
                lastValueOffset = valueAddress.ToRow - rangeAddress.FromRow;
            }
            else
            {
                lastValueOffset = valueAddress.ToCol - rangeAddress.FromCol;
            }
            return true;
        }

        internal static int GetMaxIndex(IRangeInfo returnArray)
        {
            return returnArray.Size.NumberOfRows > returnArray.Size.NumberOfCols ?
                    returnArray.Size.NumberOfRows : returnArray.Size.NumberOfCols;
        }

        internal static int GetMatchIndex(int ix, IRangeInfo returnArray, LookupMatchMode matchMode, bool asc)
        {
            if (ix > -1) return ix;
            var result = ~ix;
            if (matchMode == LookupMatchMode.ExactMatchReturnNextSmaller)
            {
                result = result - 1;
            }
            else if (matchMode == LookupMatchMode.ExactMatchReturnNextLarger)
            {
                var adjustment = asc ? 0 : -1;
                var max = GetMaxIndex(returnArray);
                result = result >= max ? max : result + adjustment;
            }
            return result;
        }

        internal static int GetMatchIndex(object lookupValue, List<LookupSearchItem> searchItems, LookupSearchMode searchMode, LookupMatchMode matchMode)
        {
            var saf = searchMode == LookupSearchMode.StartingAtFirst;
            var startIx = saf ? 0 : searchItems.Count - 1;
            var endIx = saf ? searchItems.Count - 1 : 0;
            var incrementor = saf ? 1 : -1;

            var comparer = new LookupComparer(matchMode);
            for (var ix = startIx; saf ? ix <= endIx : ix > endIx; ix += incrementor)
            {
                var item = searchItems[ix];
                var cr = comparer.Compare(lookupValue, item.Value);
                if (cr == 0)
                {
                    return item.OriginalIndex;
                }
                else if (cr < 0)
                {
                    if (matchMode == LookupMatchMode.ExactMatchReturnNextSmaller && ix > 0)
                    {
                        return searchItems[ix - 1].OriginalIndex;
                    }
                    else if (matchMode == LookupMatchMode.ExactMatchReturnNextLarger)
                    {
                        return ix < searchItems.Count - 1 ? searchItems[ix + 1].OriginalIndex : searchItems[ix].OriginalIndex;
                    }
                }
            }
            return -1;
        }
    }
}