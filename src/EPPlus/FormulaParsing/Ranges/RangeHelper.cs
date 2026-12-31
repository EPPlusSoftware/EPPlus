/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  03/03/2026         EPPlus Software AB           Virtual InMemoryRange support
 *************************************************************************************************/

using OfficeOpenXml.FormulaParsing.LexicalAnalysis;

using System;
using System.Collections.Generic;

namespace OfficeOpenXml.FormulaParsing.Ranges
{
    /// <summary>
    /// Helper methods for working with range physical/logical size.
    /// </summary>
    internal static class RangeHelper
    {
        /// <summary>
        /// Returns the effective number of data rows for a range.
        /// For virtual InMemoryRanges: the physical row count.
        /// For worksheet-backed ranges: constrained by worksheet dimension.
        /// For other ranges: Size.NumberOfRows.
        /// </summary>
        internal static int GetPhysicalRows(IRangeInfo range)
        {
            if (range is InMemoryRange imr)
                return imr.PhysicalRows;

            if (!range.IsInMemoryRange && range.Worksheet?.Dimension != null)
            {
                var adjusted = range.GetAddressDimensionAdjusted(0);
                if (adjusted != null)
                {
                    // If the adjusted address is invalid (no column overlap),
                    // the range column has no data at all
                    if (adjusted.FromCol > adjusted.ToCol || adjusted.FromRow > adjusted.ToRow)
                        return 0;
                    var rangeFromRow = range.Address != null
                                ? range.Address.FromRow : adjusted.FromRow;
                    return adjusted.ToRow - rangeFromRow + 1;
                }
            }

            return range.Size.NumberOfRows;
        }

        /// <summary>
        /// Returns the number of rows that must be stored when ranges are combined in a calculation.
        /// </summary>
        /// <param name="ranges">The ranges</param>
        /// <param name="logicalRows">The number of rows in the highest range</param>
        internal static int GetPhysicalRows(IEnumerable<IRangeInfo> ranges, int logicalRows)
        {
            var physicalRows = 0;
            foreach (var range in ranges)
            {
                physicalRows = Math.Max(physicalRows, GetPhysicalRows(range));
                var rows = range.Size.NumberOfRows;
                if (rows > 1 && rows < logicalRows)
                {
                    //The rows below a smaller range are #N/A, so the rows inside it can't share a value with them.
                    physicalRows = Math.Max(physicalRows, rows);
                }
            }
            return physicalRows;
        }

        /// <summary>
        /// Returns the cells to loop through in a range. The virtual rows of a calculated range all have the same values,
        /// so they are returned as a single row together with the number of rows.
        /// </summary>
        /// <param name="range">The range</param>
        /// <param name="virtualCells">The cells in one virtual row</param>
        /// <param name="virtualRowCount">The number of virtual rows, 0 if there are none</param>
        /// <returns>All other cells</returns>
        internal static IEnumerable<ICellInfo> GetCells(IRangeInfo range, out IEnumerable<ICellInfo> virtualCells, out int virtualRowCount)
        {
            if (range is InMemoryRange imr && imr.HasVirtualValues)
            {
                virtualCells = imr.GetVirtualCells();
                virtualRowCount = imr.Size.NumberOfRows - imr.PhysicalRows;
                return imr.GetPhysicalCells();
            }
            virtualCells = null;
            virtualRowCount = 0;
            return range;
        }

        /// <summary>
        /// Returns the address of a single cell in the range, or null if the range is not a reference to a worksheet.
        /// </summary>
        internal static FormulaRangeAddress GetCellAddress(IRangeInfo range, int rowOffset, int colOffset)
        {
            var a = range.Address;
            if (range.IsInMemoryRange || a == null) return null;
            var row = a.FromRow + rowOffset;
            var col = a.FromCol + colOffset;
            return new FormulaRangeAddress(a._context, a.WorksheetIx, row, col, row, col) { ExternalReferenceIx = a.ExternalReferenceIx };
        }
    }
}