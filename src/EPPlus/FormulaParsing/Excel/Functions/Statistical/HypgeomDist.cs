/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/31/2026         EPPlus Software AB       Initial release
 *************************************************************************************************/
using OfficeOpenXml.FormulaParsing.Excel.Functions.Helpers;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using System;
using System.Collections.Generic;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Statistical
{
    [FunctionMetadata(
        Category = ExcelFunctionCategory.Statistical,
        EPPlusVersion = "8.8",
        Description = "Returns the hypergeometric distribution.",
        SupportsArrays = true)]
    internal class HypgeomDist : ExcelFunction
    {
        public override int ArgumentMinLength => 4;

        public override ExcelFunctionArrayBehaviour ArrayBehaviour => ExcelFunctionArrayBehaviour.Custom;

        public override void ConfigureArrayBehaviour(ArrayBehaviourConfig config)
        {
            config.SetArrayParameterIndexes(0, 1, 2, 3, 4);
        }

        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            return Calculate(arguments, false);
        }

        protected CompileResult Calculate(IList<FunctionArgument> arguments, bool cumulative)
        {
            var values = new double[4];
            for (var i = 0; i < 4; i++)
            {
                values[i] = Math.Floor(ArgToDecimal(arguments, i, out ExcelErrorValue error));
                if (error != null) return CompileResult.GetErrorResult(error.Type);
            }
            var x = values[0];
            var sample = values[1];
            var successes = values[2];
            var population = values[3];
            if (x < 0 || sample < 0 || successes < 0 || population < 0 || sample > population || successes > population || population >= BinomHelper.MaxTrials)
            {
                return CompileResult.GetErrorResult(eErrorType.Num);
            }
            var result = cumulative ?
                HypgeomHelper.CumulativeDistribution(x, sample, successes, population) :
                HypgeomHelper.Probability(x, sample, successes, population);
            return CreateResult(result, DataType.Decimal);
        }
    }
}
