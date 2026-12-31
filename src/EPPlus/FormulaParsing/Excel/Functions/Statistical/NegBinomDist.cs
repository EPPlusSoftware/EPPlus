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
using OfficeOpenXml.FormulaParsing.Excel.Functions.Helpers;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Information;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Statistical
{
    [FunctionMetadata(
    SupportsArrays = true,
    Category = ExcelFunctionCategory.Statistical,
    EPPlusVersion = "7.0",
    Description = "Returns the negative binomial distribution")]


    internal class NegBinomDist : ExcelFunction
    {
        public override int ArgumentMinLength => 3;

        protected virtual bool HasCumulativeArgument => false;
        public override ExcelFunctionArrayBehaviour ArrayBehaviour => ExcelFunctionArrayBehaviour.Custom;

        public override void ConfigureArrayBehaviour(ArrayBehaviourConfig config)
        {
            config.SetArrayParameterIndexes(0, 1, 2, 3);
        }
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            if (arguments.Count != (HasCumulativeArgument ? 4 : 3)) return CompileResult.GetErrorResult(eErrorType.Value);

            var numF = ArgToDecimal(arguments, 0, out ExcelErrorValue e1);
            if (e1 != null) return CompileResult.GetErrorResult(e1.Type);
            numF = Math.Floor(numF);

            var numS = ArgToDecimal(arguments, 1, out ExcelErrorValue e2);
            if (e2 != null) return CompileResult.GetErrorResult(e2.Type);
            numS = Math.Floor(numS);
            
            var probS = ArgToDecimal(arguments, 2, out ExcelErrorValue e3);
            if (e3 != null) return CompileResult.GetErrorResult(e3.Type);
            
            var cumulative = HasCumulativeArgument && ArgToBool(arguments, 3);
            if (numF < 0 || numS < 1 || probS <= 0 || probS >= 1) return CompileResult.GetErrorResult(eErrorType.Num);

            //The probability of up to numF failures is a binomial distribution with the probability of a failure.
            var trails = numF + numS;
            var result = cumulative ?
                BinomHelper.CumulativeDistrubution(numF, trails, 1 - probS) :
                BinomHelper.Probability(numF, trails, 1 - probS) * numS / trails;
            return CreateResult(result, DataType.Decimal);
        }
    }
}
