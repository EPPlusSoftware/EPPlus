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

namespace OfficeOpenXml.FormulaParsing.FormulaExpressions
{
    /// <summary>
    /// This expression represents a literal array where rows and cols are separated with comma and semicolon.
    /// </summary>
    internal class EnumerableExpression : Expression
    {
        
        private readonly IRangeInfo _range;

        internal EnumerableExpression(CompileResult result, ParsingContext ctx)
            : base(ctx)
        {
            _cachedCompileResult = result;
        }
        internal EnumerableExpression(IRangeInfo range, ParsingContext ctx)
            : base(ctx)
        {
            _range = range;
        }
        internal override ExpressionType ExpressionType => ExpressionType.Enumerable;
        /// <summary>
        /// Compiles the expression into a <see cref="CompileResult"/>
        /// </summary>
        /// <returns></returns>
        public override CompileResult Compile()
        {
            if(_cachedCompileResult==null)
            {
                _cachedCompileResult = new CompileResult(_range, DataType.ExcelRange);
            }
            return _cachedCompileResult;
        }

        public override Expression Negate()
        {
            // Negate a copy, as the array constant is used every time the formula is calculated.
            var negatedResult = new CompileResult(new InMemoryRange((IRangeInfo)Compile().Result), DataType.ExcelRange).Negate();
            return new EnumerableExpression(negatedResult, Context);
        }
        internal override ExpressionStatus Status
        {
            get;
            set;
        } = ExpressionStatus.CanCompile;
    }
}
