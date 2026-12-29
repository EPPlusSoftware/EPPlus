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
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using OfficeOpenXml.FormulaParsing.Ranges;
using System;
using System.Collections.Generic;
using System.Linq;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions
{
    [FunctionMetadata(
        Category = ExcelFunctionCategory.Statistical,
        EPPlusVersion = "4",
        Description = "Returns the number of cells (of a supplied range), that satisfy a set of given criteria",
        IntroducedInExcelVersion = "2007")]
    internal class CountIfs : RangeCriteriaFunction
    {
        public override int ArgumentMinLength => 2;
        public override ExcelFunctionParametersInfo ParametersInfo => new ExcelFunctionParametersInfo(new Func<int, FunctionParameterInformation>((argumentIndex) =>
        {
            if(argumentIndex == 0)
            {
                return FunctionParameterInformation.Normal;
            }
            if (argumentIndex % 2 == 0)
            {
                return FunctionParameterInformation.AdjustCriteriaParameterAddress;
            }
            return FunctionParameterInformation.IgnoreErrorInPreExecute;
        }));
        public override void GetNewParameterAddress(IList<CompileResult> args, int index, ParsingContext ctx, ref Queue<FormulaRangeAddress> addresses)
        {
            if (args[index].Result is IRangeInfo criteriaRange)
            {
                IEnumerable<int> matchIndexes = GetMatchingIndicesFromArguments(criteriaRange, 0, args, ctx, index);
                EnqueueMatchingAddresses(criteriaRange, criteriaRange, matchIndexes, ref addresses);
            }
        }
        public override void ConfigureArrayBehaviour(ArrayBehaviourConfig config)
        {
            config.IgnoreNumberOfArgsFromStart = 1;
            config.ArrayArgInterval = 2;
        }
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            GetArguments(context, arguments, out List<RangeOrValue> argRanges, out List<RangeOrValue> criteria, out int cols, out int rows, 0);
            if (cols == 1 && rows == 1)
            {
                var result = GetCountValue(context, argRanges, criteria, 0, 0);
                return CreateResult(result, DataType.Decimal);
            }
            else
            {
                var retRange = new InMemoryRange(rows, (short)cols);
                for (var r = 0; r < rows; r++)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        var result = GetCountValue(context, argRanges, criteria, r, c);
                        retRange.SetValue(r, c, result);
                    }
                }
                return CreateDynamicArrayResult(retRange, DataType.ExcelRange);
            }
        }


        private double GetCountValue(ParsingContext context, List<RangeOrValue> argRanges, List<RangeOrValue> criteria, int row, int col)
        {
            CriteriaMatches GetMatches(int ix) => GetMatchIndexes(argRanges[ix], GetCriteriaValue(criteria[ix], row, col), context, false);

            if (argRanges.Count == 1)
            {
                var matches = GetMatches(0);
                return matches.MatchesBlankCells ? matches.Area.NumberOfCellsInRange - matches.Area.NumberOfCells + matches.Count : matches.Count;
            }

            var matchesBlankCells = GetMatchesBlankCells(criteria, row, col, context);
            var firstArea = new UsedArea(argRanges[0].Range);
            for (var ix = 0; ix < argRanges.Count; ix++)
            {
                var area = ix == 0 ? firstArea : new UsedArea(argRanges[ix].Range);
                if (!matchesBlankCells[ix] || !area.HasSameSize(firstArea))
                {
                    return GetIndexesMatchingAll(area, matchesBlankCells, GetMatches).Count;
                }
            }

            // All criteria match blank cells, so subtract the cells that don't match from the number of cells in the range.
            var count = firstArea.NumberOfCellsInRange;
            var previous = new List<CriteriaMatches>(argRanges.Count);
            for (var ix = 0; ix < argRanges.Count; ix++)
            {
                var matches = GetMatches(ix);
                var nonMatching = matches.GetNonMatchingIndexes();
                foreach (var p in previous)
                {
                    nonMatching = p.Filter(nonMatching, matches.Area);
                }
                count -= nonMatching.Count;
                previous.Add(matches);
            }
            return count;
        }
    }
}
