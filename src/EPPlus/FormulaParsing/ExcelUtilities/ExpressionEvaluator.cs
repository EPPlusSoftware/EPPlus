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
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.DateAndTime;
using OfficeOpenXml.FormulaParsing.Excel.Operators;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.Utils;
using OfficeOpenXml.Utils.TypeConversion;

namespace OfficeOpenXml.FormulaParsing.ExcelUtilities
{
    internal class ExpressionEvaluator
    {
        private readonly WildCardValueMatcher2 _wildCardValueMatcher;
        private readonly ParsingContext _parsingContext;
        private readonly TimeStringParserV2 _timeStringParser = new TimeStringParserV2();
        private string _criteria;
        private CultureInfo _criteriaCulture;
        private int _operatorLength;
        private bool _criteriaIsNumber;
        private double _criteriaNumber;

        public ExpressionEvaluator(ParsingContext ctx)
            : this(new WildCardValueMatcher2(), ctx)
        {

        }

        public ExpressionEvaluator(WildCardValueMatcher2 wildCardValueMatcher, ParsingContext ctx)
        {
            _wildCardValueMatcher = wildCardValueMatcher;
            _parsingContext = ctx;
        }

        private string GetNonAlphanumericStartChars(string expr)
        {
            var result = string.Empty;
            if (!string.IsNullOrEmpty(expr))
            {
                expr = expr.Trim();
                if (expr.Length > 0 && (expr[0] == '<' || expr[0] == '>'))
                {
                    var hasTwoChars = expr.Length > 1 && (expr[1] == '=' || (expr[0] == '<' && expr[1] == '>'));
                    return expr.Substring(0, hasTwoChars ? 2 : 1);
                }
                if (expr.Length > 1 && !char.IsLetterOrDigit(expr[0]) && !char.IsLetterOrDigit(expr[1]))
                {
                    if (char.IsWhiteSpace(expr[1]))
                        result = expr.Substring(0, 1);
                    else
                        result = expr.Substring(0, 2);
                }
                else if (expr.Length > 0 && !char.IsLetterOrDigit(expr[0]))
                {
                    result = expr.Substring(0, 1);
                }
            }
            
            return result;
        }

        private bool EvaluateOperator(object left, object right, IOperator op)
        {
            var leftResult = CompileResultFactory.Create(left);
            var rightResult = CompileResultFactory.Create(right);
            var result = op.Apply(leftResult, rightResult, _parsingContext, false);
            if (result.DataType != DataType.Boolean)
            {
                return false;
            }
            return (bool)result.Result;
        }

        private static bool TryConvertToDouble(object value, bool convertText, out double number)
        {
            if (value is double d)
            {
                number = d;
                return true;
            }
            if (value is string s)
            {
                number = 0d;
                return convertText && TryParseCriteriaNumber(s, out number);
            }
            if (ConvertUtil.IsExcelNumeric(value))
            {
                number = ConvertUtil.GetValueDouble(value);
                return true;
            }
            number = 0d;
            return false;
        }

        private static bool TryParseNumber(string text, out double number)
        {
            return double.TryParse(text, out number) && !double.IsNaN(number) && !double.IsInfinity(number);
        }

        /// <summary>
        /// Reads a number in a criteria. Like Excel, it also supports formats such as 5%, %5, (5) and - 5.
        /// </summary>
        private static bool TryParseCriteriaNumber(string text, out double number)
        {
            if (TryParseNumber(text, out number)) return true;

            var start = 0;
            var end = text.Length - 1;
            var isPercent = false;
            var hasSign = false;
            var isNegative = false;
            while (start <= end)
            {
                var first = text[start];
                var last = text[end];
                if (char.IsWhiteSpace(first))
                {
                    start++;
                }
                else if (char.IsWhiteSpace(last))
                {
                    end--;
                }
                else if (first == '%' || last == '%')
                {
                    if (isPercent) return false;
                    isPercent = true;
                    if (first == '%') start++;
                    else end--;
                }
                else if (first == '-' || first == '+' || (first == '(' && last == ')'))
                {
                    if (hasSign) return false;
                    hasSign = true;
                    isNegative = first != '+';
                    start++;
                    if (first == '(') end--;
                }
                else
                {
                    break;
                }
            }
            if (start > end || !(isPercent || hasSign) || char.IsLetter(text[start])) return false;

            const NumberStyles style = NumberStyles.AllowDecimalPoint | NumberStyles.AllowThousands | NumberStyles.AllowExponent;
            if (!double.TryParse(text.Substring(start, end - start + 1), style, CultureInfo.CurrentCulture, out number) || double.IsNaN(number) || double.IsInfinity(number)) return false;
            if (isPercent) number /= 100d;
            if (isNegative) number = -number;
            return true;
        }

        /// <summary>
        /// Returns true if any of the supplied expressions evaluates to true
        /// </summary>
        /// <param name="left">The object to evaluate</param>
        /// <param name="expressions">The expressions to evaluate the object against</param>
        /// <returns>True if any of the supplied expressions evaluates to true</returns>
        public bool Evaluate(object left, IEnumerable<string> expressions)
        {
            if (expressions == null || !expressions.Any()) return false;
            foreach(var expression in expressions)
            {
                if(Evaluate(left, expression))
                {
                    return true;
                }
            }
            return false;
        }
        /// <summary>
        /// Returns true if the supplied expression evaluates to true
        /// </summary>
        /// <param name="left">The object to evaluate</param>
        /// <param name="expression">The expressions to evaluate the object against</param>
        /// <returns></returns>
        public bool Evaluate(object left, string expression)
        {
            if (expression == string.Empty)
            {
                return left == null || left.ToString() == string.Empty;
            }
            if (expression == "=" && left == null) return true;
            ParseCriteria(expression);
            if (TryEvaluateLogicalValue(left, expression, _operatorLength, out bool isMatch)) return isMatch;
            if (_criteriaIsNumber) return EvaluateNumber(left, expression, _operatorLength, _criteriaNumber);
            var operatorCandidate = GetNonAlphanumericStartChars(expression);
            if(!string.IsNullOrEmpty(operatorCandidate))
            {
                if (operatorCandidate.Length > 1 && operatorCandidate.StartsWith("="))
                {
                    operatorCandidate = operatorCandidate.Substring(1);
                    expression = expression.Substring(1);
                }
                // ignore the wildcard operator *
                if (operatorCandidate != "*")
                {
                    IOperator op;
                    if (OperatorsDict.CriteriaOperators.TryGetValue(operatorCandidate, out op))
                    {
                        var right = expression.Replace(operatorCandidate, string.Empty);
                        if (left == null && string.IsNullOrEmpty(right))
                        {
                            return op.Operator == Operators.Equals;
                        }
                        if (left == null ^ string.IsNullOrEmpty(right))
                        {
                            return op.Operator == Operators.NotEqualTo;
                        }
                        double leftNum, rightNum;
                        DateTime date;
                        bool rightIsNumeric = TryConvertStringToDouble(right, out rightNum);
                        bool convertText = rightIsNumeric && (op.Operator == Operators.Equals || op.Operator == Operators.Minus);
                        bool leftIsNumeric = TryConvertToDouble(left, convertText, out leftNum);
                        bool rightIsDate = DateTime.TryParse(right, out date);
                        if (rightIsNumeric && op.Operator == Operators.Minus)
                        {
                            rightNum *= -1;
                            op = OperatorsDict.AllOperators["="];
                        }
                        if (leftIsNumeric && rightIsNumeric)
                        {
                            return EvaluateOperator(leftNum, rightNum, op);
                        }
                        if (leftIsNumeric && rightIsDate)
                        {
                            return EvaluateOperator(leftNum, date.ToOADate(), op);
                        }
                        if (leftIsNumeric != rightIsNumeric)
                        {
                            return op.Operator == Operators.NotEqualTo;
                        }
                        if (rightIsNumeric == false)
                        {
                            var result = _wildCardValueMatcher.IsMatch(right, left);
                            switch(op.Operator)
                            {
                                case Operators.Equals:
                                    return result == 0;
                                case Operators.GreaterThanOrEqual:
                                    return result <= 0;
                                case Operators.GreaterThan:
                                    return result < 0;
                                case Operators.LessThanOrEqual:
                                    return result >= 0;
                                case Operators.LessThan:
                                    return result > 0;
                                case Operators.NotEqualTo:
                                    return result != 0;
                                default:
                                    throw new InvalidOperationException("Unsupported wildcard operator");

                            }

                        }
                        return EvaluateOperator(left, right, op);
                    }
                }
            }
            
            return _wildCardValueMatcher.IsMatch(expression, left) == 0;
        }

        /// <summary>
        /// Handles the cases where the value or the criteria is TRUE or FALSE. A logical value is only equal to, less than or greater than another logical value.
        /// </summary>
        private static bool TryEvaluateLogicalValue(object left, string expression, int operatorLength, out bool isMatch)
        {
            isMatch = false;
            if (expression == null) return false;

            var first = expression[0];
            var criteria = IsOperand(expression, operatorLength, "TRUE");
            var isLogicalCriteria = criteria || IsOperand(expression, operatorLength, "FALSE");
            var isLogicalValue = left is bool;
            if (!isLogicalValue && !isLogicalCriteria) return false;

            var isNotEqualTo = operatorLength == 2 && expression[1] == '>';
            if (!isLogicalValue || !isLogicalCriteria)
            {
                isMatch = isNotEqualTo;
                return true;
            }

            var value = (bool)left;
            if (isNotEqualTo)
            {
                isMatch = value != criteria;
            }
            else if (value == criteria)
            {
                isMatch = operatorLength != 1 || first == '=';
            }
            else
            {
                isMatch = first == (value ? '>' : '<');
            }
            return true;
        }

        /// <summary>
        /// The same criteria is normally evaluated for many cells in a row, so the last one is kept.
        /// </summary>
        private void ParseCriteria(string expression)
        {
            var culture = CultureInfo.CurrentCulture;
            if (expression == _criteria && ReferenceEquals(culture, _criteriaCulture)) return;

            _criteria = expression;
            _criteriaCulture = culture;
            _operatorLength = GetComparisonOperatorLength(expression);
            _criteriaNumber = 0d;
            _criteriaIsNumber = expression != null && TryParseCriteriaNumber(expression.Substring(_operatorLength), out _criteriaNumber);
        }

        /// <summary>
        /// Compares a value with a criteria that is a number. A number stored as text is only equal to a number when the operator is = or omitted.
        /// </summary>
        private static bool EvaluateNumber(object left, string expression, int operatorLength, double criteria)
        {
            var isEquals = operatorLength == 0 || expression[0] == '=';
            var isNotEqualTo = operatorLength == 2 && expression[1] == '>';
            if (!TryConvertToDouble(left, isEquals, out double value)) return isNotEqualTo;
            var result = CompareNumbers(value, criteria);
            if (isEquals) return result == 0;
            if (isNotEqualTo) return result != 0;
            if (result == 0) return operatorLength == 2;
            return expression[0] == (result > 0 ? '>' : '<');
        }

        /// <summary>
        /// Compares two numbers with 15 significant digits, as Excel does.
        /// </summary>
        internal static int CompareNumbers(double x, double y)
        {
            if (x == y) return 0;
            if (Math.Abs(x - y) <= Math.Abs(y) * 2E-14)
            {
                x = RoundTo15Digits(x);
                y = RoundTo15Digits(y);
            }
            return x.CompareTo(y);
        }

        private static double RoundTo15Digits(double value)
        {
            return double.Parse(value.ToString("G15", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
        }

        private static int GetComparisonOperatorLength(string expression)
        {
            if (string.IsNullOrEmpty(expression)) return 0;
            var first = expression[0];
            if (first == '=') return 1;
            if (first != '<' && first != '>') return 0;
            return expression.Length > 1 && (expression[1] == '=' || (first == '<' && expression[1] == '>')) ? 2 : 1;
        }

        private static bool IsOperand(string expression, int operatorLength, string operand)
        {
            return expression.Length == operatorLength + operand.Length
                && string.Compare(expression, operatorLength, operand, 0, operand.Length, StringComparison.OrdinalIgnoreCase) == 0;
        }

        private bool TryConvertStringToDouble(string right, out double result)
        {
            result = 0d;
            if (TryParseNumber(right, out double val))
            {
                result = val;
                return true;
            }
            // Time-like strings ("10:04", "7 AM") go to the time parser; everything
            // else is offered to DateTime.TryParse first so date criteria like
            // ">=2026-2-1" compare against the actual date serial rather than the
            // time-string parser's midnight fallback (which would yield 0).
            if (!LooksLikeTime(right) && DateTime.TryParse(right, out DateTime date))
            {
                result = date.ToOADate();
                return true;
            }
            var timeVal = _timeStringParser.Parse(right);
            if (double.IsNaN(timeVal))
            {
                return false;
            }
            result = timeVal;
            return true;
        }

        private static bool LooksLikeTime(string s)
        {
            if (string.IsNullOrEmpty(s)) return false;
            if (s.IndexOf(':') >= 0) return true;
            var trimmed = s.TrimEnd();
            if (trimmed.Length >= 2)
            {
                var suffix = trimmed.Substring(trimmed.Length - 2);
                if (string.Equals(suffix, "AM", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(suffix, "PM", StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }
    }
}
