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
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.Utils;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Engineering
{
    [FunctionMetadata(
       Category = ExcelFunctionCategory.Engineering,
       EPPlusVersion = "7.0",
       Description = "Returns the sum of two or more complex numbers in x + yi or x + yj text format.")]
    internal class ImSum : ImFunctionBase
    {
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var realPart = 0d;
            var imagPart = 0d;
            var imaginarySuffix = string.Empty;
            foreach (var value in GetValues(arguments, false))
            {
                var error = GetComplexNumbers(value, out double real, out double imag, out string suffix);
                if (error.HasValue)
                {
                    return CompileResult.GetErrorResult(error.Value);
                }
                if (!TryCombineSuffixes(ref imaginarySuffix, suffix))
                {
                    return CompileResult.GetErrorResult(eErrorType.Value);
                }
                realPart += real;
                imagPart += imag;
            }
            return CreateComplexResult(realPart, imagPart, imaginarySuffix);
        }
    }
}
