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

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Engineering
{
    [FunctionMetadata(
     Category = ExcelFunctionCategory.Engineering,
     EPPlusVersion = "7.0",
     Description = "Returns the tangent of a complex number in x+yi or x+yj text format.")]
    internal class ImTan : ImFunctionBase
    {

        public override string NamespacePrefix => "_xlfn.";
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var error = GetComplexNumbers(arguments[0].Value, out double real, out double imag, out string imaginarySuffix);
            if (error.HasValue)
            {
                return CompileResult.GetErrorResult(error.Value);
            }
            var sinh = Math.Sinh(imag);
            var divisor = Math.Pow(Math.Cos(real), 2) + sinh * sinh;
            if (double.IsInfinity(divisor))
            {
                return CreateComplexResult(0d, Math.Sign(imag), imaginarySuffix);
            }
            return CreateComplexResult(Math.Sin(real) * Math.Cos(real) / divisor, sinh * Math.Cosh(imag) / divisor, imaginarySuffix);
        }
    }
}
