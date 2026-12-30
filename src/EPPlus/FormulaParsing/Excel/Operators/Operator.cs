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
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using OfficeOpenXml.FormulaParsing.Ranges;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Diagnostics;

namespace OfficeOpenXml.FormulaParsing.Excel.Operators
{
    /// <summary>
    /// Implementation of operators in formula calculation.
    /// </summary>
    [DebuggerDisplay("Operator: {GetOperator()}")]
    internal class Operator : IOperator
    {
        internal const int PrecedenceColon = 0;
        internal const int PrecedenceIntersect = 1;
        internal const int PrecedencePercent = 3;
        internal const int PrecedenceExp = 4;
        internal const int PrecedenceMultiplyDivide = 6;
        internal const int PrecedenceIntegerDivision = 8;
        internal const int PrecedenceModulus = 10;
        internal const int PrecedenceAddSubtract = 12;
        internal const int PrecedenceConcat = 15;
        internal const int PrecedenceComparison = 25;
        internal const int PrecedenceAssign = 50;
        internal const string IntersectIndicator = " ";
        internal const string AssignIndicator = "asg";

        private Operator() { }

        private Operator(Operators @operator, int precedence, Func<CompileResult, CompileResult, ParsingContext, CompileResult> implementation)
        {
            _implementation = implementation;
            _precedence = precedence;
            _operator = @operator;
        }


        private readonly Func<CompileResult, CompileResult, ParsingContext, CompileResult> _implementation;
        private readonly int _precedence;
        private readonly Operators _operator;

        int IOperator.Precedence
        {
            get { return _precedence; }
        }

        Operators IOperator.Operator
        {
            get { return _operator; }
        }

        internal Operators GetOperator()
        {
            return _operator;
        }

        /// <summary>
        /// Apply
        /// </summary>
        /// <param name="left"></param>
        /// <param name="right"></param>
        /// <param name="ctx"></param>
        /// <param name="ignoreErrors"></param>
        /// <returns></returns>
        public CompileResult Apply(CompileResult left, CompileResult right, ParsingContext ctx, bool ignoreErrors = false)
        {
            if(!ignoreErrors)
            {
                if (left.Result is ExcelErrorValue)
                {
                    return new CompileResult(left.Result, DataType.ExcelError);
                }
                else if (right.Result is ExcelErrorValue)
                {
                    return new CompileResult(right.Result, DataType.ExcelError);
                }
            }
            
            return _implementation(left, right, ctx);
        }

        private static bool CanDoNumericOperation(CompileResult l, CompileResult r)
        {
            return (l.IsNumeric || l.IsNumericString || l.IsPercentageString || l.IsDateString || l.Result is IRangeInfo) &&
                (r.IsNumeric || r.IsNumericString || r.IsPercentageString || r.IsDateString || r.Result is IRangeInfo);
        }

        private static CompileResult CreateCompileResult(CompileResultType resultType1, CompileResultType resultType2, object val, DataType dt)
        {
            return CreateCompileResult(resultType1, resultType2, val, dt, null);
        }

        private static CompileResult CreateCompileResult(CompileResultType resultType1, CompileResultType resultType2, object val, DataType dt, FormulaRangeAddress fra)
        {
            if(resultType1 == CompileResultType.DynamicArray_AlwaysSetCellAsDynamic || resultType1 == CompileResultType.DynamicArray)
            {
                return new DynamicArrayCompileResult(val, dt, fra, resultType1);
            }
            else if(resultType2 == CompileResultType.DynamicArray_AlwaysSetCellAsDynamic || resultType2 == CompileResultType.DynamicArray)
            {
                return new DynamicArrayCompileResult(val, dt, fra, resultType2);
            }
            else if(val is ExcelErrorValue errorVal)
            {
                return new CompileResult(errorVal);
            }
            else if(val is double d && (double.IsNaN(d) || double.IsInfinity(d)))
            {
                //Excel returns #NUM! when the result of an operation is out of range.
                return new CompileResult(ExcelErrorValue.Create(eErrorType.Num));
            }
            else
            {
                return new CompileResult(val, dt);
            }
        }

        private static IOperator _plus;
        /// <summary>
        /// Operator plus
        /// </summary>
        public static IOperator Plus
        {
            get
            {
                return _plus ?? (_plus = new Operator(Operators.Plus, PrecedenceAddSubtract, (l, r, ctx) =>
                {
                    l = l == null || l.Result == null ? CompileResult.ZeroInt : l;
                    r = r == null || r.Result == null ? CompileResult.ZeroInt : r;
                    ExcelErrorValue errorVal;
                    if (EitherIsError(l, r, out errorVal))
                    {
                        return CreateCompileResult(l.ResultType, r.ResultType, errorVal, DataType.ExcelError);
                    }
                    if (l.DataType == DataType.Integer && r.DataType == DataType.Integer)
                    {
                        return CreateCompileResult(l.ResultType, r.ResultType, l.ResultNumeric + r.ResultNumeric, DataType.Integer);
                    }
                    if(l.DataType == DataType.ExcelRange || r.DataType == DataType.ExcelRange)
                    {
                        return RangeOperationsOperator.Apply(l, r, Operators.Plus, ctx);
                    }
                    else if (CanDoNumericOperation(l, r))
                    {
                        return CreateCompileResult(l.ResultType, r.ResultType, l.ResultNumeric + r.ResultNumeric, DataType.Decimal);
                    }
                    return new CompileResult(eErrorType.Value);
                }));
            }
        }

        private static IOperator _minus;
        /// <summary>
        /// Minus operator
        /// </summary>
        public static IOperator Minus
        {
            get
            {
                return _minus ?? (_minus = new Operator(Operators.Minus, PrecedenceAddSubtract, (l, r, ctx) =>
                {
                    l = l == null || l.Result == null ? CompileResult.ZeroInt : l;
                    r = r == null || r.Result == null ? CompileResult.ZeroInt : r;
                    ExcelErrorValue errorVal;
                    if (EitherIsError(l, r, out errorVal))
                    {
                        return CreateCompileResult(l.ResultType, r.ResultType, errorVal, DataType.ExcelError);
                    }
                    if (l.DataType == DataType.Integer && r.DataType == DataType.Integer)
                    {
                        return CreateCompileResult(l.ResultType, r.ResultType, l.ResultNumeric - r.ResultNumeric, DataType.Integer);
                    }
                    if (l.DataType == DataType.ExcelRange || r.DataType == DataType.ExcelRange)
                    {
                        return RangeOperationsOperator.Apply(l, r, Operators.Minus, ctx);
                    }
                    else if (CanDoNumericOperation(l, r))
                    {
                        return CreateCompileResult(l.ResultType, r.ResultType, l.ResultNumeric - r.ResultNumeric, DataType.Decimal);
                    }

                    return new CompileResult(eErrorType.Value);
                }));
            }
        }

        private static IOperator _multiply;
        /// <summary>
        /// Multiply
        /// </summary>
        public static IOperator Multiply
        {
            get
            {
                return _multiply ?? (_multiply = new Operator(Operators.Multiply, PrecedenceMultiplyDivide, (l, r, ctx) =>
                {
                    l = l ?? CompileResult.ZeroInt;
                    r = r ?? CompileResult.ZeroInt;
                    ExcelErrorValue errorVal;
                    if (EitherIsError(l, r, out errorVal))
                    {
                        return CreateCompileResult(l.ResultType, r.ResultType, errorVal, DataType.ExcelError);
                    }
                    if (l.DataType == DataType.Integer && r.DataType == DataType.Integer)
                    {
                        return CreateCompileResult(l.ResultType, r.ResultType, l.ResultNumeric * r.ResultNumeric, DataType.Integer);
                    }
                    if (l.DataType == DataType.ExcelRange || r.DataType == DataType.ExcelRange)
                    {
                        return RangeOperationsOperator.Apply(l, r, Operators.Multiply, ctx);
                    }
                    else if (CanDoNumericOperation(l, r))
                    {
                        return CreateCompileResult(l.ResultType, r.ResultType, l.ResultNumeric * r.ResultNumeric, DataType.Decimal);
                    }
                    return new CompileResult(eErrorType.Value);
                }));
            }
        }

        private static IOperator _divide;
        /// <summary>
        /// Divide
        /// </summary>
        public static IOperator Divide
        {
            get
            {
                return _divide ?? (_divide = new Operator(Operators.Divide, PrecedenceMultiplyDivide, (l, r, ctx) =>
                {
                    if (EitherIsError(l, r, out ExcelErrorValue errorVal))
                    {
                        return CreateCompileResult(l.ResultType, r.ResultType, errorVal, DataType.ExcelError);
                    }
                    if (!CanDoNumericOperation(l, r))
                    {
                        return new CompileResult(eErrorType.Value);
                    }
                    var left = l.ResultNumeric;
                    var right = r.ResultNumeric;
                    if (r.DataType != DataType.ExcelRange && Math.Abs(right - 0d) < double.Epsilon)
                    {
                        var eVal = ExcelErrorValue.Create(eErrorType.Div0);
                        return CreateCompileResult(l.ResultType, r.ResultType, eVal, DataType.ExcelError);
                    }
                    if (l.DataType == DataType.ExcelRange || r.DataType == DataType.ExcelRange)
                    {
                        return RangeOperationsOperator.Apply(l, r, Operators.Divide, ctx);
                    }
                    return CreateCompileResult(l.ResultType, r.ResultType, left / right, DataType.Decimal);
                }));
            }
        }
        /// <summary>
        /// Exp
        /// </summary>
        public static IOperator Exp
        {
            get
            {
                return new Operator(Operators.Exponentiation, PrecedenceExp, (l, r, ctx) =>
                    {
                        if (l == null && r == null)
                        {
                            var eVal = ExcelErrorValue.Create(eErrorType.Value);
                            return CreateCompileResult(l.ResultType, r.ResultType, eVal, DataType.ExcelError);
                        }
                        l = l ?? CompileResult.ZeroInt;
                        r = r ?? CompileResult.ZeroInt;
                        if (l.DataType == DataType.ExcelRange || r.DataType == DataType.ExcelRange)
                        {
                            return RangeOperationsOperator.Apply(l, r, Operators.Exponentiation, ctx);
                        }
                        if (CanDoNumericOperation(l, r))
                        {
                            var res = Math.Pow(l.ResultNumeric, r.ResultNumeric);
                            return CreateCompileResult(l.ResultType, r.ResultType, res, DataType.Decimal);
                        }
                        if (l.DataType == DataType.String || r.DataType == DataType.String)
                        {
                            return CompileResult.GetErrorResult(eErrorType.Value);
                        }
                        if (l.Result is ExcelErrorValue)
                        {
                            return new CompileResult(l.Result, DataType.ExcelError);
                        }
                        else if (r.Result is ExcelErrorValue)
                        {
                            return new CompileResult(r.Result, DataType.ExcelError);
                        }
                        return CompileResult.ZeroDecimal;
                    });
            }
        }

        private static string CompileResultToString(CompileResult c)
        {
            var value = c.ResultValue;
            if (c.IsNumeric && !(value is bool))
            {
                var d = c.ResultNumeric;
                return d == 0d ? "0" : d.ToString("G15"); //Zero can be negative, which .NET converts to "-0".
            }
            return ConvertUtil.GetValueText(value);
        }
        /// <summary>
        /// Concat
        /// </summary>
        public static IOperator Concat
        {
            get
            {
                return new Operator(Operators.Concat, PrecedenceConcat, (l, r, ctx) =>
                    {
                        if (l.DataType == DataType.ExcelError)
                        {
                            return l;
                        }
                        else if (r.DataType == DataType.ExcelError)
                        {
                            return r;
                        }
                        l = l ?? new CompileResult(string.Empty, DataType.String);
                        r = r ?? new CompileResult(string.Empty, DataType.String);
                        if (l.DataType == DataType.ExcelRange || r.DataType == DataType.ExcelRange)
                        {
                            return RangeOperationsOperator.Apply(l, r, Operators.Concat, ctx);
                        }
                        var lStr = l.Result != null ? CompileResultToString(l) : string.Empty;
                        var rStr = r.Result != null ? CompileResultToString(r) : string.Empty;
                        var res = string.Concat(lStr, rStr);
                        return CreateCompileResult(l.ResultType, r.ResultType, res, DataType.String);
                    });
            }
        }

        static IOperator _colon=null;
        /// <summary>
        /// Colon
        /// </summary>
        public static IOperator Colon
        {
            get
            {
                if (_colon == null)
                {
                    _colon = new Operator(Operators.Colon, PrecedenceColon, (l, r, ctx) =>
                      {
                          FormulaRangeAddress result;
                          if (l.Address != null)
                          {
                              result = l.Address;
                              if (result.Address.WorksheetIx < -1)
                              {
                                  result.WorksheetIx = (short)ctx.CurrentCell.WorksheetIx;
                              }
                          }
                          else
                          {
                              return new AddressCompileResult(eErrorType.Value);
                          }
                          
                          if (r.Address != null)
                          {
                              if (result.WorksheetIx != r.Address.WorksheetIx && r.Address.WorksheetIx != short.MinValue)
                              {
                                  result.WorksheetIx = -1;
                              }
                              else
                              {
                                  result.FromRow = result.FromRow < r.Address.FromRow ? result.FromRow : r.Address.FromRow;
                                  result.FromCol = result.FromCol < r.Address.FromCol ? result.FromCol : r.Address.FromCol;
                                  result.ToRow = result.ToRow > r.Address.ToRow ? result.ToRow : r.Address.ToRow;   
                                  result.ToCol = result.ToCol > r.Address.ToCol ? result.ToCol : r.Address.ToCol;
                                  
                              }
                          }
                          else
                          {
                                  return new AddressCompileResult(eErrorType.Value);
                          }
                          if(result.Address.ExternalReferenceIx > 0)
                          {
                              return new AddressCompileResult(new EpplusExcelExternalRangeInfo(result.Address.ExternalReferenceIx, result.Address.WorksheetIx, result.FromRow, result.FromCol, result.ToRow, result.ToCol, ctx), DataType.ExcelRange, result);
                          }

                          return new AddressCompileResult(new RangeInfo(result), DataType.ExcelRange,result);
                      });
                }
                return _colon;
            }
        }

        static IOperator _intersect = null;
        /// <summary>
        /// Intersect operator
        /// </summary>
        public static IOperator Intersect
        {
            get
            {
                if (_intersect == null)
                {
                    _intersect = new Operator(Operators.Intersect, PrecedenceIntersect,
                                   (l, r, ctx) =>
                                   {
                                       if (l.DataType == DataType.ExcelError) return l;
                                       if (r.DataType == DataType.ExcelError) return r;
                                       FormulaRangeAddress la, ra;
                                       if(l.Result is IRangeInfo left)
                                       {
                                           la = left.Address;
                                       }
                                       else if (l.Address != null)
                                       {
                                           la = l.Address;
                                       }
                                       else
                                       {
                                           la = null;
                                       }

                                       if (r.Result is IRangeInfo right)
                                       {
                                           ra = right.Address;
                                       }
                                       else if (r.Address != null)
                                       {
                                           ra = r.Address;
                                       }
                                       else
                                       {
                                           ra = null;
                                       }

                                       if (la != null && ra != null && la.WorksheetIx == ra.WorksheetIx)
                                       {
                                           var iA = la.Intersect(ra);
                                           if (iA == null)
                                           {
                                               return new CompileResult(eErrorType.Null);
                                           }
                                           var intersectRange = ctx.ExcelDataProvider.GetRange(iA);
                                           return new AddressCompileResult(intersectRange, DataType.ExcelRange, iA);
                                           
                                       }
                                       return new CompileResult(eErrorType.Value);
                                   });
                }
                return _intersect;
            }
        }

        private static IOperator _greaterThan;
        /// <summary>
        /// Greater than operator
        /// </summary>
        public static IOperator GreaterThan
        {
            get
            {
                return _greaterThan ??
                       (_greaterThan =
                           new Operator(Operators.GreaterThan, PrecedenceComparison, (l, r, ctx) => 
                           {
                               if (l.DataType == DataType.ExcelRange || r.DataType == DataType.ExcelRange)
                               {
                                   return RangeOperationsOperator.Apply(l, r, Operators.GreaterThan, ctx);
                               }
                               return Compare(l, r, (compRes) => compRes > 0);
                           }));
            }
        }

        private static IOperator _eq;
        /// <summary>
        /// Equals operator
        /// </summary>
        public static IOperator Eq
        {
            get
            {
                return _eq ??
                       (_eq =
                           new Operator(Operators.Equals, PrecedenceComparison, (l, r, ctx) => 
                           {
                               if (l.DataType == DataType.ExcelRange || r.DataType == DataType.ExcelRange)
                               {
                                   return RangeOperationsOperator.Apply(l, r, Operators.Equals, ctx);
                               }
                               return Compare(l, r, (compRes) => compRes == 0); 
                               
                           }));
            }
        }

        private static IOperator _notEqualsTo;
        /// <summary>
        /// Not equals to
        /// </summary>
        public static IOperator NotEqualsTo
        {
            get
            {
                return _notEqualsTo ??
                    (_notEqualsTo =
                           new Operator(Operators.NotEqualTo, PrecedenceComparison, (l, r, ctx) =>
                           {
                               if (l.DataType == DataType.ExcelRange || r.DataType == DataType.ExcelRange)
                               {
                                   return RangeOperationsOperator.Apply(l, r, Operators.NotEqualTo, ctx);
                               }
                               return Compare(l, r, (compRes) => compRes != 0);

                           }));
            }
        }

        private static IOperator _greaterThanOrEqual;
        /// <summary>
        /// Greater than or equal
        /// </summary>
        public static IOperator GreaterThanOrEqual
        {
            get
            {
                return _greaterThanOrEqual ??
                       (_greaterThanOrEqual =
                           new Operator(Operators.GreaterThanOrEqual, PrecedenceComparison, (l, r, ctx) => 
                           {
                               if (l.DataType == DataType.ExcelRange || r.DataType == DataType.ExcelRange)
                               {
                                   return RangeOperationsOperator.Apply(l, r, Operators.GreaterThanOrEqual, ctx);
                               }
                               return Compare(l, r, (compRes) => compRes >= 0); 
                           }));
            }
        }

        private static IOperator _lessThan;
        /// <summary>
        /// Less than
        /// </summary>
        public static IOperator LessThan
        {
            get
            {
                return _lessThan ??
                       (_lessThan =
                           new Operator(Operators.LessThan, PrecedenceComparison, (l, r, ctx) =>
                           {
                               if (l.DataType == DataType.ExcelRange || r.DataType == DataType.ExcelRange)
                               {
                                   return RangeOperationsOperator.Apply(l, r, Operators.LessThan, ctx);
                               }
                               return Compare(l, r, (compRes) => compRes < 0);
                           }));
            }
        }

        private static IOperator _lessThanOrEqual;
        /// <summary>
        /// Less than or equal
        /// </summary>
        public static IOperator LessThanOrEqual
        {
            get
            {
                return _lessThanOrEqual ?? 
                    (_lessThanOrEqual = 
                        new Operator(Operators.LessThanOrEqual, PrecedenceComparison, (l, r, ctx) => 
                        {
                            if (l.DataType == DataType.ExcelRange || r.DataType == DataType.ExcelRange)
                            {
                                return RangeOperationsOperator.Apply(l, r, Operators.LessThanOrEqual, ctx);
                            }
                            return Compare(l, r, (compRes) => compRes <= 0); 
                        }));
            }
        }

        private static IOperator _assign;
        public static IOperator Assign
        {
            get
            {
                return _assign ??
                    (_assign =
                        new Operator(Operators.Assign, PrecedenceAssign, (l, r, cts) =>
                        {
                            if (l.DataType != DataType.Variable)
                            {
                                return CompileResult.GetErrorResult(eErrorType.Value);
                            }
                            var variable = l.Result as VariableExpression;
                            variable.SetValue(variable.Name, r);
                            return new CompileResult(variable, DataType.Variable);
                        }));
            }
        }

        private static object GetObjFromOther(CompileResult obj, CompileResult other)
        {
            if (obj.Result == null)
            {
                if (other.DataType == DataType.String) return string.Empty;
                else return 0d;
            }
            return obj.ResultValue;
        }

        internal static CompileResult Compare(CompileResult l, CompileResult r, Func<int, bool> comparison )
        {
            ExcelErrorValue errorVal;
            if (EitherIsError(l, r, out errorVal))
            {
                return new CompileResult(errorVal);
            }
            object left, right;
            left = GetObjFromOther(l, r);
            right = GetObjFromOther(r, l);
            var isNumL = ConvertUtil.IsNumericOrDate(left) && left is not bool;
            var isNumR = ConvertUtil.IsNumericOrDate(right) && right is not bool;
            if(l.DataType == DataType.Empty && r.DataType == DataType.Boolean && r.ResultValue is bool rb && !rb)
            {
                return CreateCompileResult(l.ResultType, r.ResultType, true, DataType.Boolean);
            }
            else if(r.DataType == DataType.Empty && l.DataType == DataType.Boolean && l.ResultValue is bool lb && !lb)
            {
                return CreateCompileResult(l.ResultType, r.ResultType, true, DataType.Boolean);
            }
            if (isNumL && isNumR)
            {
                var lnum = ConvertUtil.GetValueDouble(left);
                var rnum = ConvertUtil.GetValueDouble(right);
                // Excel compares numbers from 2^1023 exactly with the operators, but not in functions.
                var comparisonResult = Math.Abs(lnum) < 8.98846567431158E+307 ? RoundingHelper.CompareNumbers(lnum, rnum) : lnum.CompareTo(rnum);
                return CreateCompileResult(l.ResultType, r.ResultType, comparison(comparisonResult), DataType.Boolean);
            }
            else if(isNumL || isNumR)
            {
                var comparisonResult = isNumL ? -1 : 1;
                return CreateCompileResult(l.ResultType, r.ResultType, comparison(comparisonResult), DataType.Boolean);
            }
            else
            {
                var comparisonResult = CompareString(left, right);
                return CreateCompileResult(l.ResultType, r.ResultType, comparison(comparisonResult), DataType.Boolean);
            }
        }

        private static int CompareString(object l, object r)
        {
            var sl = (l ?? "").ToString();
            var sr = (r ?? "").ToString();
            return string.Compare(sl, sr, StringComparison.OrdinalIgnoreCase);
        }

        private static bool  EitherIsError(CompileResult l, CompileResult r, out ExcelErrorValue errorVal)
        {
            if (l.DataType == DataType.ExcelError)
            {
                errorVal = (ExcelErrorValue) l.Result;
                return true;
            }
            if (r.DataType == DataType.ExcelError)
            {
                errorVal = (ExcelErrorValue) r.Result;
                return true;
            }
            errorVal = null;
            return false;
        }
    }
}
