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
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.Drawing.Style.Fill;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using OfficeOpenXml.Packaging.Ionic.Zlib;
using OfficeOpenXml.Utils;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Statistical;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Engineering
{
    [FunctionMetadata(
     Category = ExcelFunctionCategory.Engineering,
     EPPlusVersion = "7.0",
     Description = "Returns a complex number in x + yi or x + yj text format raised to a power")]
    internal class ImPower : ImFunctionBase
    {

       public override int ArgumentMinLength => 2;
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            if (arguments[1].Value is bool)
            {
                return CompileResult.GetErrorResult(eErrorType.Value);
            }
            var power = ArgToDecimal(arguments, 1, out ExcelErrorValue e1);
            if (e1 != null) return CreateResult(e1.Type);
            var error = GetComplexNumbers(arguments[0].Value, out double real, out double imag, out string imaginarySuffix);
            if (error.HasValue)
            {
                return CompileResult.GetErrorResult(error.Value);
            }
            if (real == 0d && imag == 0d && power <= 0d)
            {
                return CompileResult.GetErrorResult(eErrorType.Num);
            }
            var r = Math.Pow(Math.Sqrt(real * real + imag * imag), power);
            var angle = Math.Atan2(imag, real) * power;
            return CreateComplexResult(r * Math.Cos(angle), r * Math.Sin(angle), imaginarySuffix);
        }
    }
}
