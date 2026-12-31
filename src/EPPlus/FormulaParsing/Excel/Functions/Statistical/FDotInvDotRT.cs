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
using OfficeOpenXml;
using OfficeOpenXml.FormulaParsing;
using OfficeOpenXml.FormulaParsing.Excel.Functions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Helpers;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using System.Collections.Generic;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Statistical
{
    [FunctionMetadata(
     Category = ExcelFunctionCategory.Statistical,
     EPPlusVersion = "7.0",
    SupportsArrays = true,
     Description = "Returns the inverse of the (right-tailed) F probability distribution. If p = F.DIST.RT(x,...), then F.INV.RT(p,...) = x. The F distribution can be used in an F-test that compares the degree of variability in two data sets. For example, you can analyze income distributions in the United States and Canada to determine whether the two countries have a similar degree of income diversity.")]
    internal class FDotInvDotRT : ExcelFunction
    {
        public override int ArgumentMinLength => 3;

        public override string NamespacePrefix => "_xlfn.";

        public override ExcelFunctionArrayBehaviour ArrayBehaviour => ExcelFunctionArrayBehaviour.Custom;

        public override void ConfigureArrayBehaviour(ArrayBehaviourConfig config)
        {
            config.SetArrayParameterIndexes(0, 1, 2);
        }

        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var probability = ArgToDecimal(arguments, 0, out ExcelErrorValue e1);
            if (e1 != null) return CompileResult.GetErrorResult(e1.Type);

            var degreeOfFreedom1 = ArgToDecimal(arguments, 1, out ExcelErrorValue e2);
            if (e2 != null) return CompileResult.GetErrorResult(e2.Type);

            var degreeOfFreedom2 = ArgToDecimal(arguments, 2, out ExcelErrorValue e3);
            if (e3 != null) return CompileResult.GetErrorResult(e3.Type);

            degreeOfFreedom1 = System.Math.Floor(degreeOfFreedom1);
            degreeOfFreedom2 = System.Math.Floor(degreeOfFreedom2);

            if (probability< 0 ||  probability > 1)
            {
                return CompileResult.GetErrorResult(eErrorType.Num);
            }
            if (degreeOfFreedom1 < 1 || degreeOfFreedom2 < 1)
            {
                return CompileResult.GetErrorResult(eErrorType.Num);
            }
            if (degreeOfFreedom2 >= System.Math.Pow(10, 10))
            {
                return CompileResult.GetErrorResult(eErrorType.Num);
            }

            if (probability == 0) return CompileResult.GetErrorResult(eErrorType.Num);
            double result;
            if (probability < 1E-6)
            {
                var y = BetaHelper.IBetaInv(probability, degreeOfFreedom2 / 2d, degreeOfFreedom1 / 2d);
                result = degreeOfFreedom2 * (1d - y) / (degreeOfFreedom1 * y);
            }
            else
            {
                result = degreeOfFreedom2 / (degreeOfFreedom1 * (1d / BetaHelper.IBetaInv(1d - probability, degreeOfFreedom1 / 2d, degreeOfFreedom2 / 2d) - 1d));
            }
            return CreateResult(result, DataType.Decimal);
        }
    }
}
