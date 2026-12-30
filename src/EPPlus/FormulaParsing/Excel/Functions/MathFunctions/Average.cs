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
using OfficeOpenXml.FormulaParsing.Ranges;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.Excel.Operators;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.Utils;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions
{
    [FunctionMetadata(
        Category = ExcelFunctionCategory.Statistical,
        EPPlusVersion = "4",
        Description = "Returns the Average of a list of supplied numbers")]
    internal class Average : HiddenValuesHandlingFunction
    {
        public Average()
        {
            IgnoreErrors = false;
        }
        public override ExcelFunctionParametersInfo ParametersInfo => new ExcelFunctionParametersInfo(new Func<int, FunctionParameterInformation>((argumentIndex) =>
        {
            return FunctionParameterInformation.IgnoreErrorInPreExecute;
        }));

        public override int ArgumentMinLength => 1;
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            double nValues = 0d;
            KahanSum result = 0d;
            foreach (var arg in arguments)
            {
                if (ShouldIgnore(arg, context)) continue;
                Calculate(arg, context, ref result, ref nValues, out eErrorType? error);
                if(error.HasValue && IgnoreErrors == false)
                {
                    return CompileResult.GetErrorResult(error.Value);
                }
            }
            var div = Divide(result.Get(), nValues);
            if (double.IsPositiveInfinity(div))
            {
                return CompileResult.GetErrorResult(eErrorType.Div0);
            }
            
            return CreateResult(div, DataType.Decimal);
            }

        private void AddCells(IEnumerable<ICellInfo> cells, int count, ParsingContext context, ref KahanSum retVal, ref double nValues, out eErrorType? error)
        {
            error = null;
            foreach (var c in cells)
            {
                if (ShouldIgnore(c, context)) continue;
                if (c.Value is ExcelErrorValue ev)
                {
                    error = ev.Type;
                    return;
                }
                if (!IsNumeric(c.Value) || IsBool(c.Value)) continue;
                nValues += count;
                retVal += c.ValueDouble * count;
            }
        }

        private void Calculate(FunctionArgument arg, ParsingContext context, ref KahanSum retVal, ref double nValues, out eErrorType? error)
        {
            error = null;
            if (ShouldIgnore(arg, context))
            {
                return;
            }
            else if (arg.IsExcelRange)
            {
                var cells = RangeHelper.GetCells(arg.ValueAsRangeInfo, out IEnumerable<ICellInfo> virtualCells, out int virtualRowCount);
                AddCells(cells, 1, context, ref retVal, ref nValues, out error);
                if (error == null && virtualRowCount > 0)
                {
                    AddCells(virtualCells, virtualRowCount, context, ref retVal, ref nValues, out error);
                }
            }
            else
            {
                if (arg.DataType==DataType.ExcelError)
                {
                    error = arg.ValueAsExcelErrorValue.Type;
                    return;
                }
                if (arg.IsOmitted)
                {
                    nValues++;
                }
                else if (arg.Value != null)
                {
                    var numericValue = GetDecimalSingleArgument(arg);
                    if (numericValue.HasValue)
                    {
                        nValues++;
                        retVal += numericValue.Value;
                    }
                    else if(arg.Address==null)
                    {
                        error = eErrorType.Value;
                        return;
                    }
                }
            }
        }
    }
}
