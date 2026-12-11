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
        Description = "Rounds a number away from zero (i.e. rounds a positive number up and a negative number down), to a given number of digits",
        SupportsArrays = true)]
    internal class Roundup : ExcelFunction
    {
        public override ExcelFunctionArrayBehaviour ArrayBehaviour => ExcelFunctionArrayBehaviour.FirstArgCouldBeARange;

        public override int ArgumentMinLength => 2;
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            if (arguments[0].Value == null) return CreateResult(0d, DataType.Decimal);
            var dNumber = ArgToDecimal(arguments, 0, out ExcelErrorValue e1, context.Configuration.PrecisionAndRoundingStrategy);
            if (e1 != null) return CompileResult.GetErrorResult(e1.Type);
            var nDigits = ArgToInt(arguments, 1, out ExcelErrorValue e2);
            if (e2 != null) return CompileResult.GetErrorResult(e2.Type);
            var rawNumber = ArgToDecimal(arguments, 0, out ExcelErrorValue _);
            if (!Rounddown.CanRoundAsDecimal(rawNumber, nDigits))
            {
                return CreateResult(Rounddown.RoundAwayOrTowardsZero(rawNumber, nDigits, true), DataType.Decimal);
            }
            var number = (decimal)dNumber;
            double result = (double)((number >= 0) 
                ? System.Math.Ceiling(number * (decimal)Math.Pow(10, nDigits)) / (decimal)Math.Pow(10, nDigits)
                : System.Math.Floor(number * (decimal)Math.Pow(10, nDigits)) / (decimal)Math.Pow(10, nDigits));
            return CreateResult(result, DataType.Decimal);
        }
    }
}
