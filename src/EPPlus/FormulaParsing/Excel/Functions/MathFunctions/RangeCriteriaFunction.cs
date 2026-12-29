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
using OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup;
using OfficeOpenXml.FormulaParsing.ExcelUtilities;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using OfficeOpenXml.FormulaParsing.Ranges;
using OfficeOpenXml.FormulaParsing.Utilities;
using OfficeOpenXml.Sorting.Internal;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using Require = OfficeOpenXml.FormulaParsing.Utilities.Require;


namespace OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions
{
    internal abstract class RangeCriteriaFunction : HiddenValuesHandlingFunction
    {
        protected static void GetArguments(ParsingContext context, IList<FunctionArgument> arguments, out List<RangeOrValue> argRanges, out List<RangeOrValue> criteria, out int cols, out int rows, int startIndex)
        {
            argRanges = new List<RangeOrValue>();
            criteria = new List<RangeOrValue>();
            cols = 1;
            rows = 1;
            for (var ix = startIndex; ix < arguments.Count; ix += 2)
            {
                var arg = arguments[ix];
                if (arg.IsExcelRange)
                {
                    var rangeInfo = arg.ValueAsRangeInfo;
                    argRanges.Add(new RangeOrValue { Range = rangeInfo });
                }
                else
                {
                    if (arg.Address != null && arg.Address.FromRow != arg.Address.ToRow && arg.Address.FromCol != arg.Address.ToCol)
                    {
                        var wsIx = arg.Address.WorksheetIx < 0 ? context.CurrentCell.WorksheetIx : arg.Address.WorksheetIx;
                        var rangeInfo = context.ExcelDataProvider.GetRange(wsIx, arg.Address.FromRow, arg.Address.FromCol);
                        argRanges.Add(new RangeOrValue { Range = rangeInfo });
                    }
                    else
                    {
                        argRanges.Add(new RangeOrValue { Value = arg.Value });
                    }
                }
                var argCriteria = arguments[ix + 1];
                if (argCriteria.IsExcelRange)
                {
                    var rangeInfo = argCriteria.ValueAsRangeInfo;
                    criteria.Add(new RangeOrValue { Range = rangeInfo });
                    if (rangeInfo.GetNCells() > 1)
                    {
                        if (cols < rangeInfo.Size.NumberOfCols)
                        {
                            cols = rangeInfo.Size.NumberOfCols;
                        }
                        if (rows < rangeInfo.Size.NumberOfRows)
                        {
                            rows = rangeInfo.Size.NumberOfRows;
                        }
                    }
                }
                else
                {
                    criteria.Add(new RangeOrValue { Value = argCriteria.Value });
                }
            }
        }

        protected static object GetCriteriaValue(RangeOrValue rangeOrValue, int row, int col)
        {
            if (rangeOrValue.Range == null)
            {
                return rangeOrValue.Value;
            }
            else
            {
                var range = rangeOrValue.Range;
                if (range.Size.NumberOfRows == 1)
                {
                    return range.Size.NumberOfCols > col ? range.GetOffset(0, col) : null;
                }
                if (range.Size.NumberOfCols == 1)
                {
                    return range.Size.NumberOfRows > row ? range.GetOffset(row, 0) : null;
                }
                else if (range.Size.NumberOfCols > col && range.Size.NumberOfCols > col)
                {
                    return range.GetOffset(row, col);
                }
                return null;
            }
        }

        protected bool Evaluate(object obj, object expression, ParsingContext ctx, bool convertNumericString = true)
        {
            if (expression is ExcelErrorValue e)
            {
                if (obj == null) return false;
                return obj.Equals(e);
            }

            if (obj is bool b1)
            {
                if (expression is bool b2)
                {
                    return b1 == b2;
                }
                else if (expression != null && bool.TryParse(expression.ToString(), out bool b3))
                {
                    return b1 == b3;
                }
                return false;
            }

            var expressionEvaluator = ctx.ExpressionEvaluator;
            double? candidate = default(double?);
            if (IsNumeric(obj))
            {
                candidate = ConvertUtil.GetValueDouble(obj);
                if (IsNumeric(expression))
                {
                    var dblE = ConvertUtil.GetValueDouble(expression);
                    var compResult = candidate.Value.CompareTo(dblE);
                    return compResult == 0;
                }
            }

            var expressionString = expression == null ? string.Empty : expression.ToString();
            if (candidate.HasValue)
            {
                return expressionEvaluator.Evaluate(candidate.Value, expressionString, convertNumericString);
            }
            return expressionEvaluator.Evaluate(obj, expressionString, convertNumericString);
        }

        protected List<int> GetMatchIndexes(RangeOrValue rangeOrValue, object searched, ParsingContext ctx, bool convertNumericString = true)
        {
            // Try to get from cache if we have a range with address
            if (rangeOrValue.Range != null && rangeOrValue.Range.Address != null && searched != null)
            {
                var cached = ctx.RangeCriteriaCache?.GetMatchIndexes(rangeOrValue.Range.Address, searched);
                if (cached != null)
                {
                    return cached;
                }
            }

            var result = new List<int>();
            var internalIndex = 0;

            if (rangeOrValue.Range != null)
            {
                var rangeInfo = rangeOrValue.Range;
                var address = rangeInfo.GetAddressDimensionAdjusted(0).Address;

                for (var row = address.FromRow; row <= address.ToRow; row++)
                {
                    for (var col = address.FromCol; col <= address.ToCol; col++)
                    {
                        var candidate = rangeInfo.GetValue(row, col);

                        if (searched != null)
                        {
                            if (searched is RangeOrValue critRange)
                            {
                                // Handle range criteria (less common case) - use original Evaluate
                                if (critRange.Range != null)
                                {
                                    foreach (var cell in critRange.Range)
                                    {
                                        if (Evaluate(candidate, cell.Value, ctx, convertNumericString))
                                        {
                                            result.Add(internalIndex);
                                        }
                                    }
                                }
                                else if (critRange.Value != null && Evaluate(candidate, critRange.Value, ctx, convertNumericString))
                                {
                                    result.Add(internalIndex);
                                }
                            }
                            else if (Evaluate(candidate, searched, ctx, convertNumericString))
                            {
                                result.Add(internalIndex);
                            }
                        }

                        internalIndex++;
                    }
                }
            }
            else if (searched != null && Evaluate(rangeOrValue.Value, searched, ctx, convertNumericString))
            {
                result.Add(internalIndex);
            }

            // Cache the result if we have a range with address
            // Pass rangeHasFormulas flag so cache knows whether to store it
            if (rangeOrValue.Range != null && rangeOrValue.Range.Address != null && searched != null)
            {
                ctx.RangeCriteriaCache?.SetMatchIndexes(rangeOrValue.Range.Address, searched, result);
            }

            return result;
        }

        protected void EnqueueValueRangeAddresses(IList<CompileResult> args, ParsingContext ctx, ref Queue<FormulaRangeAddress> addresses)
        {
            var criteriaRange = GetRange(args[0]);
            var valueRange = GetRange(args[2]);
            if (criteriaRange == null || valueRange == null) return;

            valueRange = ResizeValueRange(valueRange, criteriaRange);
            var criteria = args[1].Result is IRangeInfo criteriaInfo ? criteriaInfo.Select(x => x.Value) : new[] { args[1].Result };
            var matchesBlankCells = false;
            foreach (var value in criteria)
            {
                var matchIndexes = GetMatchIndexes(new RangeOrValue { Range = criteriaRange }, value, ctx);
                EnqueueMatchingAddresses(valueRange, criteriaRange, matchIndexes, ref addresses);
                matchesBlankCells |= value != null && Evaluate(null, value, ctx);
            }
            if (matchesBlankCells && !criteriaRange.IsInMemoryRange && !valueRange.IsInMemoryRange)
            {
                EnqueueAddressesOutsideDimension(valueRange, criteriaRange, addresses);
            }
        }

        /// <summary>
        /// Adds the cells in <paramref name="valueRange"/> where the cell with the same position in <paramref name="criteriaRange"/> is outside the dimension of the worksheet.
        /// </summary>
        private static void EnqueueAddressesOutsideDimension(IRangeInfo valueRange, IRangeInfo criteriaRange, Queue<FormulaRangeAddress> addresses)
        {
            var inside = criteriaRange.GetAddressDimensionAdjusted(0);
            var values = valueRange.GetAddressDimensionAdjusted(0);
            var rowOffset = valueRange.Address.FromRow - criteriaRange.Address.FromRow;
            var colOffset = valueRange.Address.FromCol - criteriaRange.Address.FromCol;
            var toRow = Math.Min(values.ToRow, criteriaRange.Address.ToRow + rowOffset);
            var toCol = Math.Min(values.ToCol, criteriaRange.Address.ToCol + colOffset);
            if (inside.FromRow > inside.ToRow || inside.FromCol > inside.ToCol)
            {
                Enqueue(values.FromRow, values.FromCol, toRow, toCol);
                return;
            }

            var firstRow = inside.FromRow + rowOffset;
            var lastRow = inside.ToRow + rowOffset;
            Enqueue(values.FromRow, values.FromCol, Math.Min(toRow, firstRow - 1), toCol);
            Enqueue(Math.Max(values.FromRow, lastRow + 1), values.FromCol, toRow, toCol);
            firstRow = Math.Max(values.FromRow, firstRow);
            lastRow = Math.Min(toRow, lastRow);
            Enqueue(firstRow, values.FromCol, lastRow, Math.Min(toCol, inside.FromCol + colOffset - 1));
            Enqueue(firstRow, Math.Max(values.FromCol, inside.ToCol + colOffset + 1), lastRow, toCol);

            void Enqueue(int fromRow, int fromCol, int lastRowToAdd, int lastColToAdd)
            {
                if (fromRow > lastRowToAdd || fromCol > lastColToAdd) return;
                addresses.Enqueue(new FormulaRangeAddress() { ExternalReferenceIx = values.ExternalReferenceIx, WorksheetIx = values.WorksheetIx, FromRow = fromRow, FromCol = fromCol, ToRow = lastRowToAdd, ToCol = lastColToAdd });
            }
        }

        private static IRangeInfo GetRange(CompileResult result)
        {
            return result.Result as IRangeInfo ?? result.Address?.GetAsRangeInfo();
        }

        //In Excel, only the top left cell of the value range is used in SUMIF and AVERAGEIF. The size is the same as for the criteria range.
        protected static IRangeInfo ResizeValueRange(IRangeInfo valueRange, IRangeInfo criteriaRange)
        {
            if (valueRange.IsInMemoryRange) return valueRange;

            var address = valueRange.Address;
            var rows = Math.Min(criteriaRange.Size.NumberOfRows, ExcelPackage.MaxRows - address.FromRow + 1);
            var cols = Math.Min(criteriaRange.Size.NumberOfCols, ExcelPackage.MaxColumns - address.FromCol + 1);
            if (rows <= valueRange.Size.NumberOfRows && cols <= valueRange.Size.NumberOfCols) return valueRange;

            return valueRange.GetOffset(0, 0, rows - 1, cols - 1) ?? valueRange;
        }

        /// <summary>
        /// Adds the addresses of the cells in <paramref name="valueRange"/> that have the same position as the matching cells in <paramref name="criteriaRange"/>.
        /// </summary>
        protected static Queue<FormulaRangeAddress> EnqueueMatchingAddresses(IRangeInfo valueRange, IRangeInfo criteriaRange, IEnumerable<int> matchIndexes, ref Queue<FormulaRangeAddress> addresses)
        {
            if (addresses == null)
            {
                addresses = new Queue<FormulaRangeAddress>();
            }
            if (valueRange.IsInMemoryRange) return addresses;

            //The match indexes are relative to the part of the criteria range that is within the dimension of the worksheet.
            var firstRow = valueRange.Address.FromRow;
            var firstCol = valueRange.Address.FromCol;
            var nCols = 1;
            if (criteriaRange != null)
            {
                var criteriaAddress = criteriaRange.GetAddressDimensionAdjusted(0);
                firstRow += criteriaAddress.FromRow - criteriaRange.Address.FromRow;
                firstCol += criteriaAddress.FromCol - criteriaRange.Address.FromCol;
                nCols = criteriaAddress.ToCol - criteriaAddress.FromCol + 1;
            }

            var valueAddress = valueRange.GetAddressDimensionAdjusted(0);
            FormulaRangeAddress currentAddress = null;
            foreach (var ix in matchIndexes)
            {
                var row = firstRow + ix / nCols;
                var col = firstCol + ix % nCols;
                if (row < valueAddress.FromRow || row > valueAddress.ToRow || col < valueAddress.FromCol || col > valueAddress.ToCol) continue;

                if (currentAddress != null && nCols == 1 && row == currentAddress.ToRow + 1)
                {
                    currentAddress.ToRow++;
                }
                else if (currentAddress != null && row == currentAddress.ToRow && col == currentAddress.ToCol + 1)
                {
                    currentAddress.ToCol++;
                }
                else
                {
                    currentAddress = new FormulaRangeAddress() { ExternalReferenceIx = valueAddress.ExternalReferenceIx, WorksheetIx = valueAddress.WorksheetIx, FromRow = row, ToRow = row, FromCol = col, ToCol = col };
                    addresses.Enqueue(currentAddress);
                }
            }

            return addresses;
        }
        /// <summary>
        /// Returns the indexes that match all criteria, relative to the first criteria range.
        /// </summary>
        protected IEnumerable<int> GetMatchingIndicesFromArguments(int argStartIx, IList<CompileResult> args, ParsingContext ctx, int maxIndex = 31, bool convertNumericStrings = true)
        {
            var firstRange = args[argStartIx].Result as IRangeInfo;
            List<int> matchIndexes = null;
            for (var ix = argStartIx; ix < maxIndex && ix + 1 < args.Count; ix += 2)
            {
                var range = args[ix].Result as IRangeInfo;
                var rangeOrValue = range != null ? new RangeOrValue { Range = range } : new RangeOrValue { Value = args[ix].ResultValue };
                var indexes = GetMatchIndexesForAnyCriteria(rangeOrValue, args[ix + 1], ctx, convertNumericStrings);
                indexes = AlignIndexes(indexes, range, firstRange);
                matchIndexes = matchIndexes == null ? indexes : matchIndexes.Intersect(indexes).ToList();
                if (matchIndexes.Count == 0) break;
            }
            return matchIndexes ?? new List<int>();
        }

        private List<int> GetMatchIndexesForAnyCriteria(RangeOrValue rangeOrValue, CompileResult criteria, ParsingContext ctx, bool convertNumericStrings)
        {
            if (!(criteria.Result is IRangeInfo criteriaInfo))
            {
                return GetMatchIndexes(rangeOrValue, criteria.ResultValue, ctx, convertNumericStrings);
            }
            if (criteriaInfo.GetNCells() == 1)
            {
                return GetMatchIndexes(rangeOrValue, criteriaInfo.GetOffset(0, 0), ctx, convertNumericStrings);
            }

            var indexes = new HashSet<int>();
            foreach (var cell in criteriaInfo)
            {
                indexes.UnionWith(GetMatchIndexes(rangeOrValue, cell.Value, ctx, convertNumericStrings));
            }
            return indexes.OrderBy(x => x).ToList();
        }

        /// <summary>
        /// The match indexes are relative to the part of the range that is within the dimension of the worksheet.
        /// That part can start or end at different positions in ranges that are not on the same rows and columns.
        /// </summary>
        protected static List<int> AlignIndexes(List<int> indexes, IRangeInfo criteriaRange, IRangeInfo valueRange)
        {
            if (indexes.Count == 0 || criteriaRange == null || valueRange == null || ReferenceEquals(criteriaRange, valueRange) || criteriaRange.IsInMemoryRange || valueRange.IsInMemoryRange) return indexes;
            if (criteriaRange.Size.NumberOfRows != valueRange.Size.NumberOfRows || criteriaRange.Size.NumberOfCols != valueRange.Size.NumberOfCols) return indexes;

            var from = criteriaRange.GetAddressDimensionAdjusted(0);
            var to = valueRange.GetAddressDimensionAdjusted(0);
            var rowOffset = from.FromRow - criteriaRange.Address.FromRow - (to.FromRow - valueRange.Address.FromRow);
            var colOffset = from.FromCol - criteriaRange.Address.FromCol - (to.FromCol - valueRange.Address.FromCol);
            var fromRows = from.ToRow - from.FromRow + 1;
            var fromCols = from.ToCol - from.FromCol + 1;
            var toRows = to.ToRow - to.FromRow + 1;
            var toCols = to.ToCol - to.FromCol + 1;
            if (rowOffset == 0 && colOffset == 0 && fromRows == toRows && fromCols == toCols) return indexes;

            var result = new List<int>(indexes.Count);
            foreach (var index in indexes)
            {
                var row = index / fromCols + rowOffset;
                var col = index % fromCols + colOffset;
                if (row >= 0 && row < toRows && col >= 0 && col < toCols)
                {
                    result.Add(row * toCols + col);
                }
            }
            return result;
        }

        protected void GetFilteredValueRange(
            ParsingContext context, 
            IRangeInfo valueRange, 
            List<RangeOrValue> argRanges,
            List<RangeOrValue> criterias,
            int row,
            int col,
            out List<int> matchIndexes,
            out List<object> flattenedRange,
            bool convertNumericString = true)
        {
            matchIndexes = GetMatchIndexes(argRanges[0], GetCriteriaValue(criterias[0], row, col), context, convertNumericString);
            matchIndexes = AlignIndexes(matchIndexes, argRanges[0].Range, valueRange);

            if (argRanges.Count > 1)
            {
                var hashSet = new HashSet<int>(matchIndexes);
                for (var ix = 1; ix < argRanges.Count && hashSet.Count > 0; ix++)
                {
                    var indexes = GetMatchIndexes(argRanges[ix], GetCriteriaValue(criterias[ix], row, col), context, convertNumericString);
                    hashSet.IntersectWith(AlignIndexes(indexes, argRanges[ix].Range, valueRange));
                }
                matchIndexes = hashSet.ToList();
            }

            // Try to get flattened range from cache only if it doesn't have formulas
            var valueAddress = valueRange.Address;
            if (valueAddress != null && !valueAddress.HasFormulas(context.Package))
            {
                flattenedRange = context.RangeCriteriaCache?.GetFlattenedRange(valueAddress);
                if (flattenedRange == null)
                {
                    // Not in cache, flatten and cache it
                    flattenedRange = RangeFlattener.FlattenRangeObject(valueRange);
                    context.RangeCriteriaCache?.SetFlattenedRange(valueAddress, flattenedRange);
                }
            }
            else
            {
                // Has formulas or no address - don't cache, always flatten fresh
                flattenedRange = RangeFlattener.FlattenRangeObject(valueRange);
            }
        }
    }
}