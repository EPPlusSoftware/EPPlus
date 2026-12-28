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
using OfficeOpenXml.FormulaParsing.Excel.Functions.Finance;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Text;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using static OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions.RoundingHelper;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup.LookupUtils
{
    internal class XlookupScanner
    {
        public XlookupScanner(
            object lookupValue,
            IRangeInfo lookupRange,
            LookupSearchMode searchMode,
            LookupMatchMode matchMode)
        {
            _lookupValue = lookupValue;
            _lookupRange = lookupRange;
            _searchMode = searchMode;
            _matchMode = matchMode;
            _comparer = new LookupComparer(matchMode);
            _isNearestMatch = matchMode == LookupMatchMode.ExactMatchReturnNextSmaller || matchMode == LookupMatchMode.ExactMatchReturnNextLarger;
            _lookupValueType = LookupBinarySearch.GetValueType(lookupValue);
            _direction = LookupRangeDirection.Undefined;
        }

        public XlookupScanner(
            object lookupValue, 
            IRangeInfo lookupRange, 
            LookupSearchMode searchMode, 
            LookupMatchMode matchMode,
            LookupRangeDirection direction)
        {
            _lookupValue = lookupValue;
            _lookupRange = lookupRange;
            _searchMode = searchMode;
            _matchMode = matchMode;
            _direction = direction;
            _comparer = new LookupComparer(matchMode);
            _isNearestMatch = matchMode == LookupMatchMode.ExactMatchReturnNextSmaller || matchMode == LookupMatchMode.ExactMatchReturnNextLarger;
            _lookupValueType = LookupBinarySearch.GetValueType(lookupValue);
        }

        private readonly object _lookupValue;
        private readonly IRangeInfo _lookupRange;
        private readonly LookupSearchMode _searchMode;
        private readonly LookupMatchMode _matchMode;
        private readonly LookupRangeDirection _direction;
        private readonly IComparer<object> _comparer;
        private readonly bool _isNearestMatch;
        private readonly LookupValueType _lookupValueType;

        private LookupRangeDirection GetLookupDirection()
        {
            if(_direction != LookupRangeDirection.Undefined)
            {
                return _direction;
            }
            if (_lookupRange.Size.NumberOfCols > 1)
            {
                return LookupRangeDirection.Horizontal;
            }
            return LookupRangeDirection.Vertical;
        }

        public int FindIndex()
        {
            if (_searchMode != LookupSearchMode.StartingAtFirst && _searchMode != LookupSearchMode.ReverseStartingAtLast)
            {
                return -1;
            }
            return FindIndexInternal();
        }

        private int FindIndexInternal()
        {
            var direction = GetLookupDirection();
            int maxItems;
            int startOffset;
            if (direction == LookupRangeDirection.Vertical)
            {
                maxItems = GetMaxItemsRow(_lookupRange, out startOffset);
            }
            else
            {
                maxItems = GetMaxItemsColumns(_lookupRange, out startOffset);
            }
            int closestBelowIx = -1;
            int closestAboveIx = -1;
            object closestBelow = null;
            object closestAbove = null;
            var closestBelowType = LookupValueType.Blank;
            var closestAboveType = LookupValueType.Blank;
            // ix is relative to the clamped start (startOffset). The value read and the
            // index returned are offset by startOffset so they stay relative to the
            // range's own FromRow/FromCol, while iteration is limited to the populated
            // area to preserve performance on open ranges (e.g. A:A).
            var ix = _searchMode == LookupSearchMode.ReverseStartingAtLast ? maxItems - 1 : 0;

            while (ix >= 0 && ix < maxItems)
            {
                var actualIx = startOffset + ix;
                object value = direction == LookupRangeDirection.Vertical ?
                    _lookupRange.GetOffset(actualIx, 0) :
                    _lookupRange.GetOffset(0, actualIx);
                if (!_isNearestMatch && value != null && _lookupValue != null && value is bool != _lookupValue is bool)
                {
                    ix += _searchMode == LookupSearchMode.StartingAtFirst ? 1 : -1;
                    continue;
                }
                var valueType = _isNearestMatch ? LookupBinarySearch.GetValueType(value) : _lookupValueType;
                var cr = Compare(_lookupValue, _lookupValueType, value, valueType);
                if (cr == 0)
                {
                    return actualIx;
                }
                else if (!_isNearestMatch)
                {
                    //Only equal values are matched.
                }
                else if (cr < 0)
                {
                    if (closestAboveIx < 0 || Compare(closestAbove, closestAboveType, value, valueType) > 0)
                    {
                        closestAbove = value;
                        closestAboveType = valueType;
                        closestAboveIx = actualIx;
                    }
                }
                else
                {
                    if (closestBelowIx < 0 || Compare(closestBelow, closestBelowType, value, valueType) < 0)
                    {
                        closestBelow = value;
                        closestBelowType = valueType;
                        closestBelowIx = actualIx;
                    }
                }
                if (_searchMode == LookupSearchMode.StartingAtFirst)
                {
                    ix++;
                }
                else
                {
                    ix--;
                }
            }
            if (_matchMode == LookupMatchMode.ExactMatchReturnNextLarger)
            {
                return closestAboveType == LookupValueType.Blank && _lookupValue != null
                    ? GetBlankPosition(direction, startOffset, maxItems, closestAboveIx)
                    : closestAboveIx;
            }
            else if (_matchMode == LookupMatchMode.ExactMatchReturnNextSmaller)
            {
                return closestBelowIx;
            }
            return -1;
        }

        private int Compare(object x, LookupValueType xType, object y, LookupValueType yType)
        {
            return xType == yType ? _comparer.Compare(x, y) : (int)xType - (int)yType;
        }

        //Blank cells are greater than all other values. Cells outside the dimension of the worksheet have not been read.
        private int GetBlankPosition(LookupRangeDirection direction, int startOffset, int items, int blankInDimension)
        {
            var size = direction == LookupRangeDirection.Vertical ? _lookupRange.Size.NumberOfRows : _lookupRange.Size.NumberOfCols;
            var end = startOffset + items;
            if (_searchMode == LookupSearchMode.StartingAtFirst)
            {
                if (startOffset > 0) return 0;
                return blankInDimension < 0 && end < size ? end : blankInDimension;
            }
            if (end < size) return size - 1;
            return blankInDimension < 0 ? startOffset - 1 : blankInDimension;
        }

        private int GetMaxItemsRow(IRangeInfo lookupRange, out int startOffset)
        {
            startOffset = 0;
            var adjusted = lookupRange.GetAddressDimensionAdjusted(0);
            if (adjusted != null)
            {
                startOffset = adjusted.FromRow - lookupRange.Address.FromRow;
                if (startOffset < 0) startOffset = 0;
                return adjusted.ToRow - adjusted.FromRow + 1;
            }
            if (lookupRange.Address.ToRow > lookupRange.Dimension.ToRow)
            {
                return lookupRange.Dimension.ToRow - lookupRange.Address.FromRow + 1;
            }
            return _lookupRange.Size.NumberOfRows;
        }

        private int GetMaxItemsColumns(IRangeInfo lookupRange, out int startOffset)
        {
            startOffset = 0;
            var adjusted = lookupRange.GetAddressDimensionAdjusted(0);
            if (adjusted != null)
            {
                startOffset = adjusted.FromCol - lookupRange.Address.FromCol;
                if (startOffset < 0) startOffset = 0;
                return adjusted.ToCol - adjusted.FromCol + 1;
            }
            if (lookupRange.Address.ToCol > lookupRange.Dimension.ToCol)
            {
                return lookupRange.Dimension.ToCol - lookupRange.Address.FromCol + 1;
            }
            return _lookupRange.Size.NumberOfCols;
        }
    }
}
