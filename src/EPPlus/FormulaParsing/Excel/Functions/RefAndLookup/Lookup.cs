using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup.LookupUtils;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup
{
    [FunctionMetadata(
        Category = ExcelFunctionCategory.LookupAndReference,
        EPPlusVersion = "4",
        Description = "Searches for a specific value in one data vector, and returns a value from the corresponding position of a second data vector",
        SupportsArrays = true)]
    internal class Lookup : ExcelFunction
    {
        public override ExcelFunctionArrayBehaviour ArrayBehaviour => ExcelFunctionArrayBehaviour.FirstArgCouldBeARange;

        public override int ArgumentMinLength => 2;
        public override ExcelFunctionParametersInfo ParametersInfo => new ExcelFunctionParametersInfo(new Func<int, FunctionParameterInformation>((argumentIndex) =>
        {
            return argumentIndex == 2 ? FunctionParameterInformation.AdjustParameterAddress : FunctionParameterInformation.Normal;
        }));

        public override void GetNewParameterAddress(IList<CompileResult> args, int index, ParsingContext ctx, ref Queue<FormulaRangeAddress> addresses)
        {
            if (addresses == null) addresses = new Queue<FormulaRangeAddress>();
            var resultAddress = args[index].Address;
            addresses.Enqueue(resultAddress);
            if (!resultAddress.IsSingleCell) return;

            var arguments = args.Select(x => new FunctionArgument(x)).ToList();
            var searchedValues = args[0].Result is IRangeInfo range ? range.Select(x => new FunctionArgument(x.Value)).ToList() : new List<FunctionArgument> { arguments[0] };
            foreach (var searchedValue in searchedValues)
            {
                arguments[0] = searchedValue;
                Find(arguments, ctx, out FormulaRangeAddress extendedAddress);
                if (extendedAddress != null) addresses.Enqueue(extendedAddress);
            }
        }

        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            return Find(arguments, context, out _);
        }

        private static CompileResult Find(IList<FunctionArgument> arguments, ParsingContext context, out FormulaRangeAddress extendedAddress)
        {
            extendedAddress = null;
            var searchedValue = arguments[0].Value ?? 0;     //If Search value is null, we should search for 0 instead
            var lookupRange = ArgToArray(arguments, 1);
            if(lookupRange == null)
            {
                return CompileResult.GetErrorResult(eErrorType.Value);
            }
            var hasResultRange = arguments.Count > 2 && (arguments[2].IsExcelRangeOrSingleCell || lookupRange.GetNCells() == 1);
            var resultRange = hasResultRange ? ArgToArray(arguments, 2) : null;
            var separateReturnVector = resultRange != null;
            var returnVector = resultRange ?? lookupRange;
            var nLookupRows = lookupRange.Size.NumberOfRows;
            var nLookupCols = lookupRange.Size.NumberOfCols;
            var index = LookupBinarySearch.BinarySearch(searchedValue, lookupRange, true, new LookupComparer(LookupMatchMode.ExactMatchReturnNextSmaller));
            index = LookupBinarySearch.GetMatchIndex(index, returnVector, LookupMatchMode.ExactMatchReturnNextSmaller, true);
            if(index < 0)
            {
                return CompileResult.GetErrorResult(eErrorType.NA);
            }
            var nReturnRows = returnVector.Size.NumberOfRows;
            var nReturnCols = returnVector.Size.NumberOfCols;
            //Excel extends a single result cell to the right, also when the lookup range is vertical.
            var extendRight = nReturnRows == 1 && nReturnCols == 1 && !returnVector.IsInMemoryRange;
            if (extendRight && index > 0)
            {
                var address = returnVector.Address;
                var col = address.FromCol + index;
                if (col > ExcelPackage.MaxColumns) return CompileResult.GetErrorResult(eErrorType.Ref);
                extendedAddress = new FormulaRangeAddress(context, address.WorksheetIx, address.FromRow, col, address.FromRow, col) { ExternalReferenceIx = address.ExternalReferenceIx };
            }
            if(nReturnRows >= nReturnCols && !extendRight)
            {
                if(separateReturnVector && nReturnCols > 1)
                {
                    return CompileResult.GetErrorResult(eErrorType.NA);
                }
                return CompileResultFactory.Create(returnVector.GetOffset(index, nReturnCols - 1));
            }
            else
            {
                if (separateReturnVector && nReturnRows > 1)
                {
                    return CompileResult.GetErrorResult(eErrorType.NA);
                }
                return CompileResultFactory.Create(returnVector.GetOffset(nReturnRows - 1, index));
            }
        }
		/// <summary>
		/// If the function is allowed in a pivot table calculated field
		/// </summary>
		public override bool IsAllowedInCalculatedPivotTableField => false;
	}
}
