/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/23/2026         EPPlus Software AB       Initial release
 *************************************************************************************************/
using System.Collections.Generic;
using System.Linq;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions
{
    internal abstract class GcdLcmFunction : ExcelFunction
    {
        protected bool TryGetNumbers(IList<FunctionArgument> arguments, ParsingContext context, out long[] numbers, out eErrorType error)
        {
            numbers = null;
            error = eErrorType.Num;
            var values = ArgsToDoubleEnumerable(arguments, context, out ExcelErrorValue e1);
            if (e1 != null)
            {
                error = e1.Type;
                return false;
            }
            if (values.Any(x => x <= -1d || x > MathHelper.MaxExactInteger)) return false;
            numbers = values.Select(x => (long)x).ToArray();
            return true;
        }

        protected CompileResult CreateIntegerResult(long result)
        {
            if (result >= MathHelper.MaxExactInteger) return CompileResult.GetErrorResult(eErrorType.Num);
            return result <= int.MaxValue
                ? CreateResult((int)result, DataType.Integer)
                : CreateResult((double)result, DataType.Decimal);
        }
    }
}
