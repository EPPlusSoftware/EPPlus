/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  21/06/2023         EPPlus Software AB       Initial release EPPlus 7
 *************************************************************************************************/
using OfficeOpenXml.FormulaParsing.Ranges;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;

namespace OfficeOpenXml.FormulaParsing.ExcelUtilities
{
    internal class RangeFlattener
    {
        /// <summary>
        /// returns a list of nullable doubles based on the supplied range.
        /// both dates and numeric values will be included.
        /// </summary>
        /// <param name="r1"></param>
        /// <param name="addNullifEmpty"></param>
        /// <returns></returns>
        public static List<double?> FlattenRange(IRangeInfo r1, bool addNullifEmpty = true)
        {
            var result = new List<double?>();
            int rows = r1 is InMemoryRange ? r1.Size.NumberOfRows : RangeHelper.GetPhysicalRows(r1);

            for (var row = 0; row < rows; row++)
            {
                for (var column = 0; column < r1.Size.NumberOfCols; column++)
                {
                    var val = r1.GetOffset(row, column);

                    if (ConvertUtil.IsNumericOrDate(val))
                    {
                        var yNum = ConvertUtil.GetValueDouble(val);

                        result.Add(yNum);
                    }
                    else if (addNullifEmpty)
                    {
                        result.Add(null);
                    }
                }
            }
            return result;
        }
        public static List<object> FlattenRangeObject(IRangeInfo r1)
        {
            var result = new List<object>();
            var address = r1.GetAddressDimensionAdjusted(0);
            for (var row = address.FromRow; row <= address.ToRow; row++)
            {
                for (var column = address.FromCol; column <= address.ToCol; column++)
                {
                    result.Add(r1.GetValue(row, column));
                }
            }
            return result;
        }
        /// <summary>
        /// Returns the numbers of two ranges as pairs. A pair is skipped if any of its cells isn't a number.
        /// </summary>
        /// <returns>The first error in the ranges, #N/A if the ranges don't have the same number of cells, otherwise null</returns>
        public static eErrorType? GetNumericPairsFromRanges(IRangeInfo r1, IRangeInfo r2, out IList<double> list1, out IList<double> list2)
        {
            list1 = new List<double>();
            list2 = new List<double>();
            if (r1.GetNCells() != r2.GetNCells()) return eErrorType.NA;

            var cols1 = r1.Size.NumberOfCols;
            var cols2 = r2.Size.NumberOfCols;
            var rows = r1.Size.NumberOfRows;
            var repeatedRows = 0;
            if (cols1 == cols2)
            {
                //All rows below the used range have the same values, so only the first of them is read.
                var physicalRows = Math.Max(RangeHelper.GetPhysicalRows(r1), RangeHelper.GetPhysicalRows(r2));
                if (physicalRows < rows)
                {
                    repeatedRows = rows - physicalRows - 1;
                    rows = physicalRows + 1;
                }
            }

            eErrorType? error1 = null, error2 = null;
            for (var row = 0; row < rows; row++)
            {
                var count = row == rows - 1 ? repeatedRows + 1 : 1;
                for (var col = 0; col < cols1; col++)
                {
                    var ix = row * cols1 + col;
                    var v1 = r1.GetOffset(row, col);
                    var v2 = r2.GetOffset(ix / cols2, ix % cols2);
                    if (v1 is ExcelErrorValue e1)
                    {
                        error1 = error1 ?? e1.Type;
                    }
                    else if (v2 is ExcelErrorValue e2)
                    {
                        error2 = error2 ?? e2.Type;
                    }
                    else if (ConvertUtil.IsExcelNumeric(v1) && ConvertUtil.IsExcelNumeric(v2))
                    {
                        var d1 = ConvertUtil.GetValueDouble(v1);
                        var d2 = ConvertUtil.GetValueDouble(v2);
                        for (var i = 0; i < count; i++)
                        {
                            list1.Add(d1);
                            list2.Add(d2);
                        }
                    }
                }
            }
            return error1 ?? error2;
        }

        /// <summary>
        /// Produces two lists based on the supplied ranges.
        /// The lists will contain all data from positions where both ranges has numeric values. 
        /// </summary>
        /// <param name="r1">range 1</param>
        /// <param name="r2">range 2</param>
        /// <param name="dataPointsEqual"></param>
        /// <param name="l1">a list containing all numeric values from <paramref name="r1"/> that has a corresponding value in <paramref name="r2"/></param>
        /// <param name="l2">a list containing all numeric values from <paramref name="r2"/> that has a corresponding value in <paramref name="r1"/></param>
        public static void GetNumericPairLists(IRangeInfo r1, IRangeInfo r2, bool dataPointsEqual, out List<double> l1, out List<double> l2)
        {
            if (dataPointsEqual)
            {
                if (r1.GetNCells() != r2.GetNCells())
                {
                    throw new ArgumentException("Ranges r1 and r2 must have the same number of cells");
                }

                var rangeValues1 = FlattenRange(r1);
                var rangeValues2 = FlattenRange(r2);
                l1 = new List<double>();
                l2 = new List<double>();
                //The lists can have different lengths, as blank rows below the used range are not included for worksheet ranges.
                var count = Math.Min(rangeValues1.Count, rangeValues2.Count);
                for (var i = 0; i < count; i++)
                {
                    if (rangeValues1[i].HasValue && rangeValues2[i].HasValue)
                    {
                        l1.Add(rangeValues1[i].Value);
                        l2.Add(rangeValues2[i].Value);
                    }
                }

            }
            else
            {
                var rangeValues1 = FlattenRange(r1);
                var rangeValues2 = FlattenRange(r2);
                l1 = new List<double>();
                l2 = new List<double>();

                for (var i = 0; i < rangeValues1.Count; i++)
                {
                    if (rangeValues1[i].HasValue)
                    {
                        l1.Add(rangeValues1[i].Value);
                    }
                }

                for (var i = 0; i < rangeValues2.Count; i++)
                {
                    if (rangeValues2[i].HasValue)
                    {
                        l2.Add(rangeValues2[i].Value);
                    }
                }
            }
        }
    }
}