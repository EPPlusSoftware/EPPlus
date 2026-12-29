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
            var valueRange = ArgToArray(arguments, 1);
            var dateRange = ArgToArray(arguments, 2);
            var hasSameSize = valueRange?.GetNCells() == dateRange?.GetNCells();
            //Excel returns #VALUE! if the first value or date is invalid, otherwise #NUM!. Different sizes are checked first, except for a single value.
            if (IsFirstCellInvalid(valueRange, hasSameSize) || IsFirstCellInvalid(dateRange, hasSameSize)) return CompileResult.GetErrorResult(eErrorType.Value);
            if (!hasSameSize || !TryGetDates(dateRange, out List<DateTime> dates) || values.Count != dates.Count)
                return CreateResult(eErrorType.Num);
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

        private static bool IsFirstCellInvalid(IRangeInfo range, bool hasSameSize)
        {
            return range != null && (hasSameSize || range.GetNCells() == 1) && !TryGetNumber(range.GetOffset(0, 0), out _);
        }

        private static bool TryGetDates(IRangeInfo range, out List<DateTime> dates)
        {
            dates = new List<DateTime>();
            if (range == null) return true;
            foreach (var c in range)
            {
                if (!TryGetNumber(c.Value, out double number) || number < 0 || number >= MaxDateNumber) return false;
                dates.Add(DateTime.FromOADate(Convert.ToInt32(number)));
            }
            return true;
        }

        private static bool TryGetNumber(object value, out double number)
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
