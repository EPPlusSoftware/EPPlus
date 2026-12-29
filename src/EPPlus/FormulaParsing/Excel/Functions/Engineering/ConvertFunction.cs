/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  05/03/2020         EPPlus Software AB         Implemented function
 *************************************************************************************************/
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using System.Collections.Generic;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Engineering
{
    /// <summary>
    /// Convert function
    /// </summary>
    [FunctionMetadata(
            Category = ExcelFunctionCategory.Engineering,
            EPPlusVersion = "5.1",
            Description = "Converts a number from one measurement system to another")]
    public class ConvertFunction : ExcelFunction
    {
        /// <summary>
        /// Minimum arguments
        /// </summary>
        public override int ArgumentMinLength => 3;
        /// <summary>
        /// Describes how the function works with input ranges and returning arrays.
        /// </summary>
        public override ExcelFunctionArrayBehaviour ArrayBehaviour => ExcelFunctionArrayBehaviour.Custom;
        /// <summary>
        /// Configures the arguments that can be arrays. A number or a unit that is an array gives one result for each value.
        /// </summary>
        /// <param name="config">The configuration of the arguments</param>
        public override void ConfigureArrayBehaviour(ArrayBehaviourConfig config)
        {
            config.SetArrayParameterIndexes(0, 1, 2);
        }
        /// <summary>
        /// Execute convert function
        /// </summary>
        /// <param name="arguments"></param>
        /// <param name="context"></param>
        /// <returns></returns>
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            for (var i = 0; i < ArgumentMinLength; i++)
            {
                if (arguments[i].DataType == DataType.Boolean) return CompileResult.GetErrorResult(eErrorType.Value);
            }
            var number = ArgToDecimal(arguments, 0, out ExcelErrorValue e1);
            if (e1 != null) return CreateResult(e1.Type);
            var fromUnit = ArgToString(arguments, 1) ?? string.Empty;
            var toUnit = ArgToString(arguments, 2) ?? string.Empty;
            var result = Conversions.Convert(number, fromUnit, toUnit);
            if(double.IsNaN(result))
            {
                return CompileResult.GetErrorResult(eErrorType.NA);
            }
            if (double.IsInfinity(result))
            {
                return CompileResult.GetErrorResult(eErrorType.Num);
            }
            return CreateResult(result, DataType.Decimal);
        }
    }
}
