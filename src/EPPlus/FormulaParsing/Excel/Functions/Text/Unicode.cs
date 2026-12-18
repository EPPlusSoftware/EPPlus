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
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using System;
using System.Collections.Generic;
using System.Text;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Text
{
    [FunctionMetadata(
        Category = ExcelFunctionCategory.Text,
        EPPlusVersion = "5.0",
        Description = "Returns the number (code point) corresponding to the first character of a supplied text string",
        IntroducedInExcelVersion = "2013",
        SupportsArrays = true)]
    internal class Unicode : ExcelFunction
    {
        public override ExcelFunctionArrayBehaviour ArrayBehaviour => ExcelFunctionArrayBehaviour.FirstArgCouldBeARange;
        public override string NamespacePrefix => "_xlfn.";
        public override int ArgumentMinLength => 1;
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var arg = ArgToString(arguments, 0);
            if (!IsString(arg, allowNullOrEmpty: false)) return CompileResult.GetErrorResult(eErrorType.Value);
            int code;
            if (char.IsHighSurrogate(arg[0]) && arg.Length > 1 && char.IsLowSurrogate(arg[1]))
            {
                code = char.ConvertToUtf32(arg[0], arg[1]);
            }
            else
            {
                code = arg[0];
            }
            return CreateResult(code, DataType.Integer);
        }
    }
}
