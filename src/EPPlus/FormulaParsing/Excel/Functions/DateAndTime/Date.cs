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
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.DateAndTime
{
    [FunctionMetadata(
        Category = ExcelFunctionCategory.DateAndTime,
        EPPlusVersion = "4",
        Description = "Returns a date, from a user-supplied year, month and day")]
    internal class Date : ExcelFunction
    {
        public override int ArgumentMinLength => 3;
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var year = ArgToInt(arguments, 0, out ExcelErrorValue e1);
            if (e1 != null) return CompileResult.GetErrorResult(e1.Type);
            
            var month = ArgToInt(arguments, 1, out ExcelErrorValue e2);
            if (e2 != null) return CompileResult.GetErrorResult(e2.Type);
            
            var day = ArgToInt(arguments, 2, out ExcelErrorValue e3);
            if (e3 != null) return CompileResult.GetErrorResult(e3.Type);
            
            //Excel adds 1900 to years between 0 and 1899. Negative years or years above 9999 returns #NUM!
            if (year < 0 || year > 9999) return CompileResult.GetErrorResult(eErrorType.Num);
            if (year < 1900) year += 1900;

            double ret;
            try
            {
                var date = new DateTime(year, 1, 1);
                month -= 1;
                date = date.AddMonths(month);
                date = date.AddDays((double)(day - 1));
                ret = date.ToOADate();
            }
            catch (ArgumentOutOfRangeException)
            {
                return CompileResult.GetErrorResult(eErrorType.Num);
            }
            //Dates before 1900-01-00 are not valid in Excel.
            if (ret < 1) return CompileResult.GetErrorResult(eErrorType.Num);
            if (ret < 60) ret--;
            return CreateResult(ret, DataType.Date);
        }
    }
}
