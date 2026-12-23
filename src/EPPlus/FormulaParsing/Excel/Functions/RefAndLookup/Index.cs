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
using OfficeOpenXml.FormulaParsing.Excel.Functions.Database;
using OfficeOpenXml.FormulaParsing.Excel.Functions.DateAndTime;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup.LookupUtils;
using OfficeOpenXml.FormulaParsing.Exceptions;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.Utils;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup
{
    [FunctionMetadata(
        Category = ExcelFunctionCategory.LookupAndReference,
        EPPlusVersion = "4",
        Description = "Returns a reference to a cell (or range of cells) for requested rows and columns within a supplied range")]
    internal class Index : ExcelFunction
    {
        public override int ArgumentMinLength => 2;

        public override ExcelFunctionArrayBehaviour ArrayBehaviour => ExcelFunctionArrayBehaviour.Custom;

        public override void ConfigureArrayBehaviour(ArrayBehaviourConfig config)
        {
            config.SetArrayParameterIndexes(1, 2);
        }
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var row = GetPosition(arguments, 1, 0, out CompileResult error);
            if (error != null) return error;
            var col = GetPosition(arguments, 2, 0, out error);
            if (error != null) return error;
            var area = GetPosition(arguments, 3, 1, out error);
            if (error != null) return error;

            if (row < 0 || col < 0 || area < 1) return CompileResult.GetErrorResult(eErrorType.Value);
            if (area > 1) return CompileResult.GetErrorResult(eErrorType.Ref);

            var arg = arguments[0];
            var range = arg.IsExcelRangeOrSingleCell ? arg.ValueAsRangeInfo : null;
            var rows = range == null ? 1 : range.Size.NumberOfRows;
            var cols = range == null ? 1 : range.Size.NumberOfCols;
            if (arguments.Count < 3 && cols > 1)
            {
                if (rows == 1)
                {
                    col = row;
                    row = 0;
                }
                else if (!range.IsInMemoryRange)
                {
                    return CompileResult.GetErrorResult(eErrorType.Ref);
                }
            }

            if (row > rows || col > cols) return CompileResult.GetErrorResult(eErrorType.Ref);
            if (range == null)
            {
                return arg.ValueIsExcelError ? CompileResult.GetErrorResult(arg.ValueAsExcelErrorValue.Type) : CreateResult(arg.Value, arg.DataType);
            }

            if (row == 0 && rows == 1) row = 1;
            if (col == 0 && cols == 1) col = 1;
            if (row > 0 && col > 0) return GetResultSingleCell(row, col, range);
            if (row == 0 && col == 0) return CreateAddressResult(range, DataType.ExcelRange);
            return CreateAddressResult(GetResultRange(row, col, range), DataType.ExcelRange);
        }

        private int GetPosition(IList<FunctionArgument> arguments, int index, int defaultValue, out CompileResult error)
        {
            error = null;
            if (index >= arguments.Count || arguments[index].Value == null) return defaultValue;
            if (arguments[index].DataType == DataType.ExcelError)
            {
                error = CompileResult.GetErrorResult(arguments[index].ValueAsExcelErrorValue.Type);
                return defaultValue;
            }
            return ArgToInt(arguments, index, RoundingMethod.Floor);
        }

        private static IRangeInfo GetResultRange(int row, int col, IRangeInfo ri)
        {

            return ri.GetOffset(
                row == 0 ? 0 : row-1,
                col == 0 ? 0 : col-1,
                row == 0 ? ri.Size.NumberOfRows - 1 : row - 1,
                col == 0 ? ri.Size.NumberOfCols - 1 : col - 1);                
        }
        private CompileResult GetResultSingleCell(int row, int col, IRangeInfo ri)
        {
            var r = row - 1;
            var c = col - 1;

            if (ri.IsInMemoryRange)
            {
                return CompileResultFactory.Create(ri.GetValue(r, c));
            }
            else
            {
                var newRange = ri.GetOffset(r, c, r, c);
                var v = newRange.GetOffset(0, 0);
                return CompileResultFactory.Create(v, newRange.Address);
            }
        }

        public override bool ReturnsReference => true;
        public override ExcelFunctionParametersInfo ParametersInfo => new ExcelFunctionParametersInfo(new Func<int, FunctionParameterInformation>((argumentIndex) =>
        {
            if (argumentIndex == 0)
            {
                return FunctionParameterInformation.IgnoreAddress;
            }
            return FunctionParameterInformation.IgnoreErrorInPreExecute;
        }));
		/// <summary>
		/// If the function is allowed in a pivot table calculated field
		/// </summary>
		public override bool IsAllowedInCalculatedPivotTableField => false;
	}
}
