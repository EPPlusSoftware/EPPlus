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
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions
{
    [FunctionMetadata(
        Category = ExcelFunctionCategory.MathAndTrig,
        EPPlusVersion = "4",
        Description = "Rounds a number towards zero, (i.e. rounds a positive number down and a negative number up), to a given number of digits",
        SupportsArrays = true)]
    internal class Rounddown : ExcelFunction
    {
        public override ExcelFunctionArrayBehaviour ArrayBehaviour => ExcelFunctionArrayBehaviour.FirstArgCouldBeARange;
        public override int ArgumentMinLength => 2;
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            if (arguments[0].Value == null) return CreateResult(0d, DataType.Decimal);
            var dNumber = ArgToDecimal(arguments, 0, out ExcelErrorValue e1, context.Configuration.PrecisionAndRoundingStrategy);
            if (e1 != null) return CompileResult.GetErrorResult(e1.Type);
            
            var nDecimals = ArgToInt(arguments, 1, out ExcelErrorValue e2);
            if (e2 != null) return CompileResult.GetErrorResult(e2.Type);
            //The significant figure rounding can not handle very small or large numbers, so these are rounded from the raw value.
            var rawNumber = ArgToDecimal(arguments, 0, out ExcelErrorValue _);
            if (!CanRoundAsDecimal(rawNumber, nDecimals))
            {
                return CreateResult(RoundAwayOrTowardsZero(rawNumber, nDecimals, false), DataType.Decimal);
            }
            var number = (decimal)dNumber;

            var nFactor = number < 0 ? -1 : 1;
            number *= nFactor;

            double result;
            if (nDecimals > 0)
            {
                result = RoundDownDecimalNumber(number, nDecimals);
            }
            else
            {
                result = (long)Math.Floor(number);
                result = result - (result % System.Math.Pow(10, (nDecimals*-1)));
            }
            return CreateResult((double)result * nFactor, DataType.Decimal);
        }

        /// <summary>
        /// The decimal based calculation avoids floating point errors, but decimal and long can not represent
        /// very small or very large numbers.
        /// </summary>
        internal static bool CanRoundAsDecimal(double number, int nDigits)
        {
            if (number == 0d) return true;
            var abs = Math.Abs(number);
            if (abs < 1E-10 || abs >= 1E15) return false;
            return nDigits <= 13 && nDigits >= -15;
        }

        /// <summary>
        /// Rounds away from zero (ROUNDUP) or towards zero (ROUNDDOWN) using double arithmetic.
        /// </summary>
        internal static double RoundAwayOrTowardsZero(double number, int nDigits, bool awayFromZero)
        {
            var factor = Math.Pow(10d, nDigits);
            var scaled = number * factor;
            if (double.IsInfinity(scaled) || double.IsInfinity(factor) || factor == 0d || Math.Abs(scaled) >= 9007199254740992d)
            {
                // The number has no digits to round at this position.
                return number;
            }
            var abs = Math.Abs(scaled);
            var rounded = awayFromZero ? Math.Ceiling(abs) : Math.Floor(abs);
            // Adding 0 avoids returning -0.
            return Math.Sign(number) * rounded / factor + 0d;
        }

        private static double RoundDownDecimalNumber(decimal number, int nDecimals)
        {
            long integerRepresentation = (long)Math.Floor(number * (decimal)Math.Pow(10d, nDecimals));
            var result = integerRepresentation / Math.Pow(10d, nDecimals);
            return result;
        }
    }
}
