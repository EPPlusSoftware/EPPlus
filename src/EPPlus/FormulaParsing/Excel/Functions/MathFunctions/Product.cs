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
        Description = "Returns the product of a supplied list of numbers")]
    internal class Product : HiddenValuesHandlingFunction
    {
        public Product()
        {
            IgnoreErrors = false;
            IgnoreHiddenValues = false;
        }

        public override int ArgumentMinLength => 1;
        internal override bool ConvertDirectArguments => true;
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            //Excel ignores omitted arguments in PRODUCT, but not in the other functions.
            var values = ArgsToDoubleEnumerable(arguments.Where(x => !x.IsOmitted), context, out ExcelErrorValue error);
            if (error != null) return CompileResult.GetErrorResult(error.Type);
            if (values.Count == 0) return CreateResult(0d, DataType.Decimal);
            var result = 1d;
            foreach (var value in values)
            {
                result *= value;
            }
            return CreateResult(result, DataType.Decimal);
        }
        public override ExcelFunctionParametersInfo ParametersInfo => new ExcelFunctionParametersInfo(new Func<int, FunctionParameterInformation>((argumentIndex) =>
        {
            return FunctionParameterInformation.IgnoreErrorInPreExecute;
        }));

    }
}
