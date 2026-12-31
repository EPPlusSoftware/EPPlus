/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/31/2026         EPPlus Software AB       Initial release
 *************************************************************************************************/
using OfficeOpenXml.FormulaParsing.ExcelUtilities;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using System.Collections.Generic;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions
{
    /// <summary>
    /// Base class for functions that calculate on pairs of numbers from two arguments, for example CORREL and SUMXMY2.
    /// </summary>
    internal abstract class NumericPairsFunctionBase : ExcelFunction
    {
        /// <summary>
        /// Returns the numbers of two arguments as pairs. If both are ranges, a pair is skipped if any of its cells isn't a number.
        /// </summary>
        /// <returns>The error to return, #N/A if the arguments don't have the same number of cells, otherwise null</returns>
        protected eErrorType? GetNumericPairs(FunctionArgument arg1, FunctionArgument arg2, ParsingContext context, out IList<double> list1, out IList<double> list2)
        {
            list1 = list2 = null;
            if (arg1.ValueIsExcelError) return arg1.ValueAsExcelErrorValue.Type;
            if (arg2.ValueIsExcelError) return arg2.ValueAsExcelErrorValue.Type;
            if (arg1.IsOmitted || arg2.IsOmitted) return eErrorType.Value;
            if (arg1.IsExcelRange && arg2.IsExcelRange)
            {
                return RangeFlattener.GetNumericPairsFromRanges(arg1.ValueAsRangeInfo, arg2.ValueAsRangeInfo, out list1, out list2);
            }
            if (arg1.IsExcelRange && arg1.ValueAsRangeInfo.GetNCells() > 1 || arg2.IsExcelRange && arg2.ValueAsRangeInfo.GetNCells() > 1)
            {
                return eErrorType.NA;
            }
            list1 = ArgsToDoubleEnumerable(arg1, context, out ExcelErrorValue error);
            if (error != null) return error.Type;
            list2 = ArgsToDoubleEnumerable(arg2, context, out error);
            if (error != null) return error.Type;
            return list1.Count == list2.Count ? null : (eErrorType?)eErrorType.NA;
        }
    }
}
