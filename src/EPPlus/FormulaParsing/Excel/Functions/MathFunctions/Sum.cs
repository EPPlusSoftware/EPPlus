/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  07/07/2023         EPPlus Software AB       Initial release EPPlus 7
 *************************************************************************************************/
using OfficeOpenXml.FormulaParsing.Ranges;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.Excel.Operators;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using System.Collections.Generic;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions
{
    [FunctionMetadata(
        Category = ExcelFunctionCategory.MathAndTrig,
        EPPlusVersion = "4",
        Description = "Returns the sum of a supplied list of numbers")]
    internal class SumV2 : ExcelFunction
    {
        public override int ArgumentMinLength => 1;
        public override string Name => "SUM";

        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            KahanSum retVal = 0d;
            if (arguments != null)
            {
                foreach (var arg in arguments)
                {
                    var c = Calculate(arg, context, out eErrorType? errType);
                    if (errType.HasValue)
                    {
                        return CompileResult.GetErrorResult(errType.Value);
                    }
                    else if(!double.IsNaN(c))
                    {
                        retVal += c;
                    }
                }
            }
            return CreateResult(retVal.Get(), DataType.Decimal);
        }

        internal static double Calculate(FunctionArgument arg, ParsingContext context, out eErrorType? errType)
        {
            KahanSum retVal = 0d;
            errType = default;
            if (arg.DataType == DataType.ExcelError)
            {
                errType = arg.ValueAsExcelErrorValue.Type;
                return double.NaN;
            }
            if (arg.Value is IRangeInfo ri)
            {
                var cells = RangeHelper.GetCells(ri, out IEnumerable<ICellInfo> virtualCells, out int virtualRowCount);
                foreach (var c in cells)
                {
                    if (c.Value is ExcelErrorValue ev)
                    {
                        errType = ev.Type;
                        return double.NaN;
                    }
                    retVal += c.ValueDouble;
                }
                if (virtualRowCount > 0)
                {
                    foreach (var c in virtualCells)
                    {
                        if (c.Value is ExcelErrorValue ev)
                        {
                            errType = ev.Type;
                            return double.NaN;
                        }
                        retVal += c.ValueDouble * virtualRowCount;
                    }
                }
            }
            else if(arg.DataType == DataType.ExcelError)
            {
                errType = arg.ValueAsExcelErrorValue.Type;
                return double.NaN;
            }
            else
            {
                var v = GetDecimalSingleArgument(arg);
                if (v.HasValue)
                {
                    retVal += v.Value; 
                }
                else if (arg.Address == null && arg.DataType == DataType.String)
                {
                    //Text supplied directly as an argument that can not be converted to a number returns #VALUE!
                    errType = eErrorType.Value;
                    return double.NaN;
                }
            }
            return retVal.Get();
        }
    }
}
