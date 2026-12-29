/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
  12/23/2026         EPPlus Software AB       Shared rounding for the CEILING and FLOOR functions
 *************************************************************************************************/
using System;
using System.Collections.Generic;
using System.Globalization;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions
{
    /// <summary>
    /// Base class for the CEILING and FLOOR functions.
    /// </summary>
    internal abstract class RoundToMultipleFunction : ExcelFunction
    {
        public override ExcelFunctionArrayBehaviour ArrayBehaviour => ExcelFunctionArrayBehaviour.FirstArgCouldBeARange;
        public override int ArgumentMinLength => 1;

        protected virtual double OmittedSignificance => 1d;

        protected abstract CompileResult Round(double number, double significance, double mode);

        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var number = ArgToDecimal(arguments, 0, out ExcelErrorValue error);
            if (error != null) return CompileResult.GetErrorResult(error.Type);

            var significance = OmittedSignificance;
            if (arguments.Count > 1)
            {
                var isOmitted = arguments[1].Value == null && arguments[1].Address == null;
                significance = ArgToDecimal(arguments, 1, isOmitted ? OmittedSignificance : 0d, out error);
                if (error != null) return CompileResult.GetErrorResult(error.Type);
            }

            var mode = 0d;
            if (arguments.Count > 2)
            {
                mode = ArgToDecimal(arguments, 2, 0d, out error);
                if (error != null) return CompileResult.GetErrorResult(error.Type);
            }
            return Round(number, significance, mode);
        }

        protected CompileResult RoundUp(double number, double significance)
        {
            return RoundToMultiple(number, significance, true);
        }

        protected CompileResult RoundDown(double number, double significance)
        {
            return RoundToMultiple(number, significance, false);
        }

        private CompileResult RoundToMultiple(double number, double significance, bool up)
        {
            if (number == 0d || significance == 0d) return CreateResult(0d, DataType.Decimal);

            var quotient = number / significance;
            var multiple = Math.Round(quotient);
            // Excel compares with 15 significant digits, so 7.1/0.1 = 70.99999999999999 counts as 71.
            var difference = Math.Abs(quotient - multiple);
            if (difference > Math.Abs(quotient) * 1E-14 || (difference > 0d && RoundTo15Digits(quotient) != multiple))
            {
                multiple = up ? Math.Ceiling(quotient) : Math.Floor(quotient);
            }

            var result = multiple * significance;
            if (double.IsInfinity(result) || double.IsNaN(result)) return CompileResult.GetErrorResult(eErrorType.Num);
            // 71 * 0.1 = 7.1000000000000005 should be 7.1, but multiples of 1/3 must keep all digits.
            if (RoundTo15Digits(significance) == significance) result = RoundTo15Digits(result);
            return CreateResult(result == 0d ? 0d : result, DataType.Decimal);
        }

        private static double RoundTo15Digits(double value)
        {
            if (Math.Floor(value) == value) return value;
            return double.Parse(value.ToString("G15", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
        }
    }
}
