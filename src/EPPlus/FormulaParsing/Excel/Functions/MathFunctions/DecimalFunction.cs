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
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using System;
using System.Collections.Generic;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions
{
    [FunctionMetadata(
        Category = ExcelFunctionCategory.MathAndTrig,
        EPPlusVersion = "8.8",
        Description = "Converts a text representation of a number in a given base into a decimal number.",
        SupportsArrays = true)]
    internal class DecimalFunction : ExcelFunction
    {
        public override string NamespacePrefix => "_xlfn.";
        public override int ArgumentMinLength => 2;

        public override ExcelFunctionArrayBehaviour ArrayBehaviour => ExcelFunctionArrayBehaviour.Custom;

        public override void ConfigureArrayBehaviour(ArrayBehaviourConfig config)
        {
            config.SetArrayParameterIndexes(0, 1);
        }

        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var text = (ArgToString(arguments, 0) ?? string.Empty).TrimStart();
            var radix = ArgToDecimal(arguments, 1, out ExcelErrorValue e1);
            if (e1 != null) return CompileResult.GetErrorResult(e1.Type);
            radix = Math.Truncate(radix);
            if (radix < 2 || radix > 36) return CompileResult.GetErrorResult(eErrorType.Num);
            if (text.Length > 255) return CompileResult.GetErrorResult(eErrorType.Value);

            var start = 0;
            var end = text.Length;
            if (radix == 16)
            {
                if (text.StartsWith("0x", StringComparison.OrdinalIgnoreCase)) start = 2;
                else if (text.StartsWith("x", StringComparison.OrdinalIgnoreCase)) start = 1;
                if (text.Length > 1 && text.EndsWith("h", StringComparison.OrdinalIgnoreCase)) end--;
            }
            else if (radix == 2 && text.Length > 1 && text.EndsWith("b", StringComparison.OrdinalIgnoreCase))
            {
                end--;
            }

            var result = 0d;
            for (var i = start; i < end; i++)
            {
                var digit = GetDigit(text[i]);
                if (digit < 0 || digit >= radix) return CompileResult.GetErrorResult(eErrorType.Num);
                result = result * radix + digit;
            }
            if (double.IsInfinity(result)) return CompileResult.GetErrorResult(eErrorType.Num);
            return CreateResult(result, DataType.Decimal);
        }

        private static int GetDigit(char c)
        {
            if (c >= '0' && c <= '9') return c - '0';
            if (c >= 'A' && c <= 'Z') return c - 'A' + 10;
            if (c >= 'a' && c <= 'z') return c - 'a' + 10;
            return -1;
        }
    }
}
