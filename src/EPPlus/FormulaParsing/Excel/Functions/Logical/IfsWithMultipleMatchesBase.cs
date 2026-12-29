using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.FormulaParsing.Ranges;
using OfficeOpenXml.Utils.TypeConversion;
using System.Collections.Generic;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Logical
{
    /// <summary>
    /// Base class for MAXIFS and MINIFS
    /// </summary>
    internal abstract class IfsWithMultipleMatchesBase : RangeCriteriaFunction
    {
        protected abstract double Select(double value1, double value2);

        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var valueRange = arguments[0].ValueAsRangeInfo;
            if (valueRange == null) return CompileResult.GetErrorResult(eErrorType.Value);
            for (var ix = 1; ix < arguments.Count; ix += 2)
            {
                var criteriaRange = arguments[ix].ValueAsRangeInfo;
                if (criteriaRange == null ||
                    criteriaRange.Size.NumberOfRows != valueRange.Size.NumberOfRows ||
                    criteriaRange.Size.NumberOfCols != valueRange.Size.NumberOfCols)
                {
                    return CompileResult.GetErrorResult(eErrorType.Value);
                }
            }

            GetArguments(context, arguments, out List<RangeOrValue> argRanges, out List<RangeOrValue> criteria, out int cols, out int rows, 1);
            if (cols == 1 && rows == 1)
            {
                var result = GetValue(context, valueRange, argRanges, criteria, 0, 0);
                return result is ExcelErrorValue error ? CompileResult.GetErrorResult(error.Type) : CreateResult(result, DataType.Decimal);
            }

            var resultRange = new InMemoryRange(rows, (short)cols);
            for (var row = 0; row < rows; row++)
            {
                for (var col = 0; col < cols; col++)
                {
                    resultRange.SetValue(row, col, GetValue(context, valueRange, argRanges, criteria, row, col));
                }
            }
            return CreateDynamicArrayResult(resultRange, DataType.ExcelRange);
        }

        private object GetValue(ParsingContext context, IRangeInfo valueRange, List<RangeOrValue> argRanges, List<RangeOrValue> criteria, int row, int col)
        {
            GetFilteredValueRange(context, valueRange, argRanges, criteria, row, col, out List<int> matchIndexes, out List<object> values);
            double? result = null;
            foreach (var index in matchIndexes)
            {
                var value = values[index];
                if (value is ExcelErrorValue) return value;
                if (ConvertUtil.IsExcelNumeric(value))
                {
                    var number = ConvertUtil.GetValueDouble(value);
                    result = result.HasValue ? Select(result.Value, number) : number;
                }
            }
            return result ?? 0d;
        }
    }
}
