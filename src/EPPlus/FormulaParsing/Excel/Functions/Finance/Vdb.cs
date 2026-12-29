/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  16/08/2023         EPPlus Software AB           EPPlus v7
 *************************************************************************************************/

using OfficeOpenXml.Encryption;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Finance
{
    [FunctionMetadata(
    Category = ExcelFunctionCategory.Financial,
    EPPlusVersion = "7.0",
    Description = "Calculates the depreciation of an asset over a specific period. Calculates the depreciation with either" +
        "double declining method or straight line method.")]
    internal class Vdb : ExcelFunction
    {
        //Each period is calculated in a loop, so a limit is needed to prevent a single formula from running forever.
        private const double MaxPeriods = 1E+8;

        public override int ArgumentMinLength => 5;
        public override ExcelFunctionArrayBehaviour ArrayBehaviour => ExcelFunctionArrayBehaviour.Custom;

        public override void ConfigureArrayBehaviour(ArrayBehaviourConfig config)
        {
            config.SetArrayParameterIndexes(0, 1, 2, 3, 4, 5);
        }

        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var cost = ArgToDecimal(arguments, 0, out ExcelErrorValue e1);
            if (e1 != null) return CompileResult.GetErrorResult(e1.Type);

            var salvage = ArgToDecimal(arguments, 1, out ExcelErrorValue e2);
            if (e2 != null) return CompileResult.GetErrorResult(e2.Type);

            var life = ArgToDecimal(arguments, 2, out ExcelErrorValue e3);
            if (e3 != null) return CompileResult.GetErrorResult(e3.Type);

            var startPeriod = ArgToDecimal(arguments, 3, out ExcelErrorValue e4);
            if (e4 != null) return CompileResult.GetErrorResult(e4.Type);

            var endPeriod = ArgToDecimal(arguments, 4, out ExcelErrorValue e5);
            if (e5 != null) return CompileResult.GetErrorResult(e5.Type);

            var factor = 2d;
            var noSwitch = false;
            if (arguments.Count > 5)
            {
                factor = ArgToDecimal(arguments, 5, out ExcelErrorValue e6);
                if (e6 != null) return CompileResult.GetErrorResult(e6.Type);
            }
            if (arguments.Count > 6) noSwitch = ArgToBool(arguments, 6);
            if (cost < 0) return CreateResult(eErrorType.Num);
            if (salvage < 0) return CreateResult(eErrorType.Num);
            if (life <= 0) return CreateResult(eErrorType.Num);
            if (startPeriod < 0) return CreateResult(eErrorType.Num);
            if (startPeriod > life) return CreateResult(eErrorType.Num);
            if (endPeriod > life) return CreateResult(eErrorType.Num);
            if (startPeriod > endPeriod) return CreateResult(eErrorType.Num);
            if (factor < 0) return CreateResult(eErrorType.Num);
            if (endPeriod > MaxPeriods) return CreateResult(eErrorType.Num);

            var assetDepreciation = (noSwitch) ? DepreciationOverPeriod(cost, salvage, life, endPeriod, factor, false) -
                                                 DepreciationOverPeriod(cost, salvage, life, startPeriod, factor, false)
                                                 :
                                                 DepreciationOverPeriod(cost, salvage, life, endPeriod, factor, true) -
                                                 DepreciationOverPeriod(cost, salvage, life, startPeriod, factor, true);

            return CreateResult(assetDepreciation, DataType.Decimal);
        }

        public static double DepreciationOverPeriod(double cost, double salvage, double life, double period, double factor, bool straightLine)
        {
            var wholePeriods = Math.Truncate(period);
            var fractionOfPeriod = period - wholePeriods;
            var cumulatedDep = 0d;
            for (var per = 0d; per < wholePeriods; per++)
            {
                cumulatedDep += GetPeriodDepreciation(cost, salvage, life, per, factor, straightLine, cumulatedDep, out _);
            }

            var nextPeriodDep = GetPeriodDepreciation(cost, salvage, life, wholePeriods, factor, straightLine, cumulatedDep, out bool isStraightLine);
            if (isStraightLine && wholePeriods > 0 && period == life) return cumulatedDep;
            return cumulatedDep + nextPeriodDep * fractionOfPeriod;
        }

        private static double GetPeriodDepreciation(double cost, double salvage, double life, double per, double factor, bool straightLine, double cumulatedDep, out bool isStraightLine)
        {
            var doubleDecliningDep = Math.Min((cost - cumulatedDep) * (factor / life), cost - salvage - cumulatedDep);
            var straightLineDep = (cost - cumulatedDep - salvage) / (life - per);
            isStraightLine = straightLine && doubleDecliningDep < straightLineDep;
            return isStraightLine ? straightLineDep : doubleDecliningDep;
        }
    }
}
