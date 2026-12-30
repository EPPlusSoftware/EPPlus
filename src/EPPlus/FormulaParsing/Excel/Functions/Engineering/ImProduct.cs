using OfficeOpenXml.FormulaParsing.Excel.Functions.Engineering.Implementations;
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
       Description = "Returns the product of 1 to 255 complex numbers in x + yi or x + yj text format.")]
    internal class ImProduct : ImFunctionBase
    {
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var realPart = 1d;
            var imagPart = 0d;
            var imaginarySuffix = string.Empty;
            foreach (var value in GetValues(arguments, true))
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
                var previousReal = realPart;
                realPart = previousReal * real - imagPart * imag;
                imagPart = previousReal * imag + imagPart * real;
            }
            return CreateComplexResult(realPart, imagPart, imaginarySuffix);
        }
    }
}
