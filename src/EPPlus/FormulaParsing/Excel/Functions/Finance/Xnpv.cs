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
using System.Linq;
using System.Text;
using OfficeOpenXml.FormulaParsing;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.Utils.TypeConversion;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Finance
{
    [FunctionMetadata(
       Category = ExcelFunctionCategory.Financial,
       EPPlusVersion = "5.2",
       Description = "Calculates the net present value for a schedule of cash flows occurring at a series of supplied dates")]
    internal class Xnpv : ExcelFunction
    {
        private const double MaxDateNumber = 2958466;   //9999-12-31 is 2958465
        public override int ArgumentMinLength => 3;
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var rate = ArgToDecimal(arguments, 0, out ExcelErrorValue e1);
            if (e1 != null) return CompileResult.GetErrorResult(e1.Type);

            var arg2 = new List<FunctionArgument> { arguments.ElementAt(1) };
            var values = ArgsToDoubleEnumerable(arg2, context, out ExcelErrorValue e2);
            if (e2 != null) return CompileResult.GetErrorResult(e2.Type);
            var dateRange = ArgToArray(arguments, 2);
            if (dateRange != null && !TryGetDateNumber(dateRange.GetOffset(0, 0), out _)) return CompileResult.GetErrorResult(eErrorType.Value);
            var dates = GetDates(dateRange, out eErrorType? dateError);
            if (values.Count != dates.Count || ArgToArray(arguments, 1)?.GetNCells() != dateRange?.GetNCells())
                return CreateResult(eErrorType.Num);
            if (dateError.HasValue) return CompileResult.GetErrorResult(dateError.Value);
            var firstDate = dates.First();
            var result = 0d;
            for(var i = 0; i < values.Count; i++)
            {
                var dt = dates.ElementAt(i);
                var val = values.ElementAt(i);
                if (dt < firstDate) return CreateResult(eErrorType.Num);
                result += val / System.Math.Pow(1d + rate, dt.Subtract(firstDate).TotalDays / 365d);
            }
            return CreateResult(result, DataType.Decimal);
        }

        private static List<DateTime> GetDates(IRangeInfo range, out eErrorType? error)
        {
            error = null;
            var dates = new List<DateTime>();
            if (range == null) return dates;
            foreach (var c in range)
            {
                if (!TryGetDateNumber(c.Value, out double number))
                {
                    error = error ?? eErrorType.Value;
                }
                else if (number < 0 || number >= MaxDateNumber)
                {
                    error = error ?? eErrorType.Num;
                    number = 0;
                }
                dates.Add(DateTime.FromOADate(Convert.ToInt32(number)));
            }
            return dates;
        }

        private static bool TryGetDateNumber(object value, out double number)
        {
            number = 0d;
            if (value is bool) return false;
            if (value is string s)
            {
                if (ConvertUtil.TryParseNumericString(s, out number)) return true;
                if (!ConvertUtil.TryParseDateString(s, out DateTime date)) return false;
                number = date.ToOADate();
                return true;
            }
            number = ConvertUtil.GetValueDouble(value);
            return true;
        }
    }
}
