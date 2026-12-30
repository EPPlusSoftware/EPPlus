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
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Engineering
{
    [FunctionMetadata(
     Category = ExcelFunctionCategory.Engineering,
     EPPlusVersion = "7.0",
     Description = "Returns the hyperbolic cosecant of a complex number in x+yi or x+yj text format.")]
    internal class ImCsch : ImFunctionBase
    {
        public override string NamespacePrefix => "_xlfn.";

        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var error = GetComplexNumbers(arguments[0].Value, out double real, out double imag, out string imaginarySuffix);
            if (error.HasValue)
            {
                return CompileResult.GetErrorResult(error.Value);
            }
            var divisor = Math.Pow(Math.Sinh(real), 2) * Math.Pow(Math.Cos(imag), 2) + Math.Pow(Math.Cosh(real), 2) * Math.Pow(Math.Sin(imag), 2);
            if (double.IsInfinity(divisor) || double.IsNaN(divisor))
            {
                return CreateReciprocalResult(Math.Sinh(real) * Math.Cos(imag), Math.Cosh(real) * Math.Sin(imag), imaginarySuffix);
            }
            var realPart = Math.Sinh(real) * Math.Cos(imag) / divisor;
            var imagPart = -Math.Cosh(real) * Math.Sin(imag) / divisor;
            return CreateComplexResult(realPart, imagPart, imaginarySuffix);
        }
    }
}
