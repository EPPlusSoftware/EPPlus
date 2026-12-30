using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Engineering
{
    [FunctionMetadata(
       Category = ExcelFunctionCategory.Engineering,
       EPPlusVersion = "7.0",
       Description = "Returns the complex conjugate of a complex number in x + yi or x + yj text format.")]
    internal class ImConjugate : ImFunctionBase
    {
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {

            var error = GetComplexNumbers(arguments[0].Value, out double real, out double imag, out string imaginarySuffix);
            if (error.HasValue)
            {
                return CompileResult.GetErrorResult(error.Value);
            }
            var realPart = real;
            var imagPart = imag * -1;

            return CreateComplexResult(realPart, imagPart, imaginarySuffix);
        }
    }
}
