/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  01/27/2020         EPPlus Software AB       Initial release EPPlus 5
 *************************************************************************************************/
using System;
using System.Collections.Generic;
using OfficeOpenXml.FormulaParsing.Exceptions;
using OfficeOpenXml.Utils.TypeConversion;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions
{
    /// <summary>
    /// Enumerable to double
    /// </summary>
    internal class DoubleEnumerableArgConverter : CollectionFlattener<ExcelDoubleCellValue>
    {
        /// <summary>
        /// Convert args to enumerable
        /// </summary>
        /// <param name="ignoreHidden"></param>
        /// <param name="ignoreErrors"></param>
        /// <param name="ignoreSubtotalAggregate"></param>
        /// <param name="arguments"></param>
        /// <param name="context"></param>
        /// <param name="ignoreNonNumeric"></param>
        /// <returns></returns>
        /// <exception cref="ExcelErrorValueException"></exception>
        public virtual IEnumerable<ExcelDoubleCellValue> ConvertArgs(bool ignoreHidden, bool ignoreErrors, bool ignoreSubtotalAggregate, IEnumerable<FunctionArgument> arguments, ParsingContext context, bool ignoreNonNumeric = false)
        {
            return base.FuncArgsToFlatEnumerable(arguments, (arg, argList) =>
                {
                    if (arg.IsExcelRange)
                    {
                        foreach (var cell in arg.ValueAsRangeInfo)
                        {
                            if(!ignoreErrors && cell.IsExcelError) throw new ExcelErrorValueException(ExcelErrorValue.Parse(cell.Value.ToString()));
                            if (!CellStateHelper.ShouldIgnore(ignoreHidden, ignoreNonNumeric, cell, context, ignoreSubtotalAggregate) && ConvertUtil.IsExcelNumeric(cell.Value))
                            {
                                var val = new ExcelDoubleCellValue(cell.ValueDouble, cell.Row, cell.Column);
                                argList.Add(val);
                            }       
                        }
                    }
                    else
                    {
                        if(!ignoreErrors && arg.ValueIsExcelError) throw new ExcelErrorValueException(arg.ValueAsExcelErrorValue);
                        if (ConvertUtil.IsExcelNumeric(arg.Value) && !CellStateHelper.ShouldIgnore(ignoreHidden, ignoreSubtotalAggregate, arg, context))
                        {
                            var val = new ExcelDoubleCellValue(ConvertUtil.GetValueDouble(arg.Value));
                            argList.Add(val);
                        }
                    }
                });
        }
        /// <summary>
        /// Convert args including range info, doubles, ints, bools and strings
        /// </summary>
        /// <param name="arguments"></param>
        /// <param name="ignoreHidden"></param>
        /// <returns></returns>
        public virtual IEnumerable<ExcelDoubleCellValue> ConvertArgsIncludingOtherTypes(IEnumerable<FunctionArgument> arguments, bool ignoreHidden)
        {
            return ConvertArgsIncludingOtherTypes(arguments, ignoreHidden, false, out ExcelErrorValue error);
        }

        /// <summary>
        /// Convert args including range info, doubles, ints, bools and strings
        /// </summary>
        /// <param name="arguments"></param>
        /// <param name="ignoreHidden"></param>
        /// <param name="error">The first error in the arguments, or #VALUE! if text supplied directly can not be converted to a number</param>
        /// <returns></returns>
        public virtual IEnumerable<ExcelDoubleCellValue> ConvertArgsIncludingOtherTypes(IEnumerable<FunctionArgument> arguments, bool ignoreHidden, out ExcelErrorValue error)
        {
            return ConvertArgsIncludingOtherTypes(arguments, ignoreHidden, true, out error);
        }

        private IEnumerable<ExcelDoubleCellValue> ConvertArgsIncludingOtherTypes(IEnumerable<FunctionArgument> arguments, bool ignoreHidden, bool convertDirectArguments, out ExcelErrorValue error)
        {
            ExcelErrorValue firstError = null;
            var values = base.FuncArgsToFlatEnumerable(arguments, (arg, argList) =>
            {
                if (firstError != null) return;
                if (arg.Value is IRangeInfo range)
                {
                    foreach (var cell in range)
                    {
                        if (ignoreHidden && cell.IsHiddenRow) continue;
                        if (convertDirectArguments)
                        {
                            var value = cell.Value;
                            if (value is double d)
                            {
                                argList.Add(new ExcelDoubleCellValue(d, cell.Row, cell.Column));
                                continue;
                            }
                            if (value == null) continue;
                            if (cell.IsExcelError)
                            {
                                firstError = ExcelErrorValue.Parse(value.ToString());
                                return;
                            }
                        }
                        argList.Add(new ExcelDoubleCellValue(cell.ValueDoubleLogical, cell.Row, cell.Column));
                    }
                }
                else if (convertDirectArguments && DoubleEnumerableArgParser.TryConvertDirectArgument(arg, out double number, out firstError))
                {
                    if (firstError == null) argList.Add(number);
                }
                else if (arg.Value is double || arg.Value is int || arg.Value is bool)
                {
                    argList.Add(Convert.ToDouble(arg.Value));
                }
                else if (arg.Value is string)
                {
                    argList.Add(0d);
                }
            });
            error = firstError;
            return values;
        }
    }
}
