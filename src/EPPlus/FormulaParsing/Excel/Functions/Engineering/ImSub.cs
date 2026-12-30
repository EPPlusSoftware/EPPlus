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
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.Utils;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Engineering
{
    [FunctionMetadata(
     Category = ExcelFunctionCategory.Engineering,
     EPPlusVersion = "7.0",
     Description = "Returns the difference of two complex numbers in x + yi or x + yj text format.")]
    internal class ImSub : ImFunctionBase
    {
        public override int ArgumentMinLength => 2;

        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var error = GetComplexNumbers(arguments[0].Value, out double real, out double imag, out string imaginarySuffix);
            if (error.HasValue)
            {
                return CompileResult.GetErrorResult(error.Value);
            }
            error = GetComplexNumbers(arguments[1].Value, out double real2, out double imag2, out string imaginarySuffix2);
            if (error.HasValue)
            {
                return CompileResult.GetErrorResult(error.Value);
            }
            if (!TryCombineSuffixes(ref imaginarySuffix, imaginarySuffix2))
            {
                return CompileResult.GetErrorResult(eErrorType.Num);
            }
            return CreateComplexResult(real - real2, imag - imag2, imaginarySuffix);
        }
    }
}
