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
using System.Xml.Linq;
using OfficeOpenXml.Core;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using OfficeOpenXml.Table;
using OfficeOpenXml.Utils.TypeConversion;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup
{
    [FunctionMetadata(
        Category = ExcelFunctionCategory.LookupAndReference,
        EPPlusVersion = "4",
        Description = "Returns a cell or range reference that is represented by a supplied text string",
        SupportsArrays = true)]
    internal class Indirect : ExcelFunction
    {
        public override int ArgumentMinLength => 1;
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var address = ArgToString(arguments, 0);
            if (string.IsNullOrEmpty(address)) return CompileResult.GetErrorResult(eErrorType.Ref);
            FormulaRangeAddress adr;
            IRangeInfo result;
            if (arguments.Count > 1)
            {
                if (!TryGetIsA1Style(arguments[1].Value, out bool isA1Style)) return CompileResult.GetErrorResult(eErrorType.Value);
                if (!isA1Style)
                {
                    if (R1C1Translator.TryTranslateReference(address, context.CurrentCell.Row, context.CurrentCell.Column, out string a1Address))
                    {
                        //The address is null if the reference is outside the worksheet.
                        if (a1Address == null) return CompileResult.GetErrorResult(eErrorType.Ref);
                        address = a1Address;
                    }
                    else if (ExcelCellBase.IsValidRangeAddress(address))
                    {
                        //A1 style is not allowed when R1C1 style is specified. Tables and defined names are handled below.
                        return CompileResult.GetErrorResult(eErrorType.Ref);
                    }
                }
            }
            if (ExcelCellBase.IsValidRangeAddress(address))
            {                
                adr = new FormulaRangeAddress(context, address);
                result = context.ExcelDataProvider.GetRange(adr);
            }
            else if (ExcelAddressBase.IsTableAddress(address))
            {
                adr = new FormulaTableAddress(context, address);
                result = context.ExcelDataProvider.GetRange(adr);
            }
            else
            {
                //Check for external Workbook
                int extRef, wsIx;
                ExcelCellBase.SplitAddress(ref address, out extRef, out wsIx, context.Package);
                var n = context.ExcelDataProvider.GetName(extRef, wsIx, address);
                if (n != null && n.Value is IRangeInfo ri)
                {
                    result=ri;
                }
                else
                {
                    return CompileResult.GetErrorResult(eErrorType.Ref);
                }
            }

            if(result.IsRef)
            {
                return CompileResult.GetErrorResult(eErrorType.Ref);
            }
            return new DynamicArrayCompileResult(result, DataType.ExcelRange, result.Address, CompileResultType.DynamicArray_AlwaysSetCellAsDynamic);
        }

        /// <summary>
        /// Reads the a1 argument. A blank value is the same as FALSE.
        /// </summary>
        /// <returns>False if the value can't be converted to a boolean</returns>
        private static bool TryGetIsA1Style(object value, out bool isA1Style)
        {
            isA1Style = false;
            if (value == null) return true;
            if (value is bool b)
            {
                isA1Style = b;
                return true;
            }
            if (value is string s && bool.TryParse(s, out isA1Style)) return true;

            var number = ConvertUtil.GetValueDouble(value, false, true);
            if (double.IsNaN(number)) return false;
            isA1Style = number != 0;
            return true;
        }

        public override bool ReturnsReference => true;
        public override bool IsVolatile => true;  //Indirect can return an relative name, so can not be cached in the expression cache.
        /// <summary>
        /// If the function is allowed in a pivot table calculated field
        /// </summary>
        public override bool IsAllowedInCalculatedPivotTableField => false;
	}
}
