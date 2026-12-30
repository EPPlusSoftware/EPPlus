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
     Description = "Returns the quotient of two complex numbers in x + yi or x + yj text format.")]
    internal class ImDiv : ImFunctionBase
    {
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
            var divisor = real2 * real2 + imag2 * imag2;
            var realPart = (real * real2 + imag * imag2) / divisor;
            var imagPart = (imag * real2 - real * imag2) / divisor;
            return CreateComplexResult(realPart, imagPart, imaginarySuffix);
        }
    }
}
