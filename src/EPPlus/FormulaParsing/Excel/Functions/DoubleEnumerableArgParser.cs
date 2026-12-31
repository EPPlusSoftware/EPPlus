/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  03/10/2023         EPPlus Software AB       Initial release EPPlus 7
 *************************************************************************************************/
using OfficeOpenXml.FormulaParsing.Ranges;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions
{
    internal class DoubleEnumerableArgParser
    {
        public DoubleEnumerableArgParser(
            IEnumerable<FunctionArgument> args, 
            ParsingContext context,
            DoubleEnumerableParseOptions options)
        {
            _args = args;
            _context = context;
            _options = options;
            _result = new List<double>();
        }

        private readonly IEnumerable<FunctionArgument> _args;
        private readonly ParsingContext _context;
        private readonly DoubleEnumerableParseOptions _options;
        private readonly List<double> _result;

        private void Parse(IEnumerable<FunctionArgument> args, DoubleEnumerableParseOptions options, out ExcelErrorValue error)
        {
            error = null;
            foreach (var arg in args)
            {
                if (arg.IsExcelRange)
                {
                    var cells = RangeHelper.GetCells(arg.ValueAsRangeInfo, out IEnumerable<ICellInfo> virtualCells, out int virtualRowCount);
                    AddCells(cells, 1, options, out error);
                    if (error == null && virtualRowCount > 0)
                    {
                        AddCells(virtualCells, options.SkipRepeatedValues ? 1 : virtualRowCount, options, out error);
                    }
                    if (error != null) return;
                }
                else if(arg.Value is IEnumerable<FunctionArgument> fArgs)
                {
                    Parse(fArgs, options, out error);
                    if (error != null) return;
                }
                else
                {
                    if (!options.IgnoreErrors && arg.ValueIsExcelError)
                    {
                        error = arg.ValueAsExcelErrorValue;
                        return;
                    }
                    if (options.ConvertDirectArguments && TryConvertDirectArgument(arg, out double number, out error))
                    {
                        if (error != null) return;
                        _result.Add(number);
                    }
                    else if (ConvertUtil.IsExcelNumeric(arg.Value) && !CellStateHelper.ShouldIgnore(options.IgnoreHiddenCells, options.IgnoreNestedSubtotalAggregate, arg, _context))
                    {
                        var val = new ExcelDoubleCellValue(ConvertUtil.GetValueDouble(arg.Value));
                        _result.Add(val);
                    }
                }
            }
        }

        private void AddCells(IEnumerable<ICellInfo> cells, int count, DoubleEnumerableParseOptions options, out ExcelErrorValue error)
        {
            error = null;
            var firstIx = _result.Count;
            foreach (var cell in cells)
            {
                if (!options.IgnoreErrors && cell.IsExcelError)
                {
                    error = ExcelErrorValue.Parse(cell.Value.ToString());
                    return;
                }
                if (!CellStateHelper.ShouldIgnore(options.IgnoreHiddenCells, options.IgnoreNonNumeric, cell, _context, options.IgnoreNestedSubtotalAggregate) && ConvertUtil.IsExcelNumeric(cell.Value))
                {
                    _result.Add(cell.ValueDouble);
                }
            }
            if (count > 1)
            {
                var values = _result.GetRange(firstIx, _result.Count - firstIx);
                for (var i = 1; i < count; i++)
                {
                    _result.AddRange(values);
                }
            }
        }

        /// <summary>
        /// Converts a logical value, text or an omitted argument to a number, if it is supplied directly and not by reference.
        /// </summary>
        /// <param name="arg">The function argument</param>
        /// <param name="number">The converted value</param>
        /// <param name="error">Set to #VALUE! if text can not be converted to a number</param>
        /// <returns>False if the argument is a reference, an array or already a number</returns>
        internal static bool TryConvertDirectArgument(FunctionArgument arg, out double number, out ExcelErrorValue error)
        {
            number = 0d;
            error = null;
            if (arg.Address != null) return false;
            var value = arg.Value;
            if (value == null) return arg.IsOmitted;
            if (value is bool b)
            {
                number = b ? 1d : 0d;
                return true;
            }
            if (!(value is string s)) return false;
            if (ConvertUtil.TryParseNumericString(s, out number)) return true;
            if (ConvertUtil.TryParseDateString(s, out DateTime date))
            {
                number = date.ToOADate();
                return true;
            }
            error = ExcelErrorValue.Create(eErrorType.Value);
            return true;
        }

        public IList<double> GetResult(out ExcelErrorValue error)
        {
            Parse(_args, _options, out error);
            if(error != null)
            {
                return new List<double>();
            }
            return _result;
        }
    }
}
