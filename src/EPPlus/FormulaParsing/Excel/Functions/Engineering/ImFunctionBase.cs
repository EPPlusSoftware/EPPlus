/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  21/06/2023         EPPlus Software AB       Initial release EPPlus 7
 *************************************************************************************************/
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Engineering
{
    [FunctionMetadata(
       Category = ExcelFunctionCategory.Engineering,
       EPPlusVersion = "7.0",
       Description = "")]
    internal abstract class ImFunctionBase : ExcelFunction
    {
        public override int ArgumentMinLength => 1;

        /// <summary>
        /// Reads the real and the imaginary part of an argument.
        /// </summary>
        /// <returns>The error to return if <paramref name="arg"/> isn't a complex number, otherwise null</returns>
        protected static eErrorType? GetComplexNumbers(object arg, out double real, out double imag, out string imaginarySuffix)
        {
            real = 0d;
            imag = 0d;
            imaginarySuffix = string.Empty;
            if (arg is bool)
            {
                return eErrorType.Value;
            }
            if (arg is ExcelErrorValue error)
            {
                return error.Type;
            }
            if (!(arg is string text))
            {
                real = ConvertUtil.GetValueDouble(arg);
                return null;
            }

            text = RemoveSpaces(text);
            if (string.IsNullOrEmpty(text))
            {
                return eErrorType.Num;
            }
            var lastChar = text[text.Length - 1];
            if (lastChar != 'i' && lastChar != 'j')
            {
                return ConvertUtil.TryParseNumericString(text, out real) ? null : (eErrorType?)eErrorType.Num;
            }

            imaginarySuffix = lastChar.ToString();
            var imagStart = GetImaginaryStart(text);
            if (imagStart > 0 && !ConvertUtil.TryParseNumericString(text.Substring(0, imagStart), out real))
            {
                return eErrorType.Num;
            }
            return TryGetImaginaryPart(text.Substring(imagStart, text.Length - imagStart - 1), out imag) ? null : (eErrorType?)eErrorType.Num;
        }

        /// <summary>
        /// Returns null if a space separates two digits, as in "1 2i".
        /// </summary>
        private static string RemoveSpaces(string text)
        {
            text = text.Trim();
            if (text.IndexOf(' ') < 0) return text;
            var sb = new StringBuilder(text.Length);
            for (var i = 0; i < text.Length; i++)
            {
                if (text[i] != ' ')
                {
                    if (i > 0 && text[i - 1] == ' ' && char.IsDigit(text[i]) && char.IsDigit(sb[sb.Length - 1]))
                    {
                        return null;
                    }
                    sb.Append(text[i]);
                }
            }
            return sb.ToString();
        }

        private static int GetImaginaryStart(string text)
        {
            for (var i = text.Length - 2; i > 0; i--)
            {
                if (IsSign(text[i]) && text[i - 1] != 'E' && text[i - 1] != 'e')
                {
                    return IsSign(text[i - 1]) ? i - 1 : i;
                }
            }
            return 0;
        }

        private static bool IsSign(char c)
        {
            return c == '+' || c == '-';
        }

        private static bool TryGetImaginaryPart(string text, out double imag)
        {
            var sign = 1d;
            if (text.Length > 1 && IsSign(text[0]) && IsSign(text[1]))
            {
                sign = text[0] == '-' ? -1d : 1d;
                text = text.Substring(1);
            }
            if (text.Length == 0 || text == "+" || text == "-")
            {
                imag = text == "-" ? -sign : sign;
                return true;
            }
            if (!ConvertUtil.TryParseNumericString(text, out imag)) return false;
            imag *= sign;
            return true;
        }

        /// <summary>
        /// Creates the result of a function that returns a complex number.
        /// </summary>
        /// <returns>The complex number as text, or #NUM! if any of the parts isn't a finite number</returns>
        protected CompileResult CreateComplexResult(double real, double imag, string imaginarySuffix)
        {
            if (double.IsNaN(real) || double.IsInfinity(real) || double.IsNaN(imag) || double.IsInfinity(imag))
            {
                return CompileResult.GetErrorResult(eErrorType.Num);
            }
            return CreateResult(GetComplexText(real, imag, imaginarySuffix), DataType.String);
        }

        /// <summary>
        /// Creates the result 1 / (real + imag i).
        /// </summary>
        protected CompileResult CreateReciprocalResult(double real, double imag, string imaginarySuffix)
        {
            if (double.IsInfinity(real) || double.IsInfinity(imag))
            {
                return CreateComplexResult(0d, 0d, imaginarySuffix);
            }
            // Divides by the larger part first, as the sum of the squares can be too large for a double.
            if (Math.Abs(real) >= Math.Abs(imag))
            {
                var ratio = imag / real;
                var divisor = real + imag * ratio;
                return CreateComplexResult(1d / divisor, -ratio / divisor, imaginarySuffix);
            }
            else
            {
                var ratio = real / imag;
                var divisor = real * ratio + imag;
                return CreateComplexResult(ratio / divisor, -1d / divisor, imaginarySuffix);
            }
        }

        internal static string GetComplexText(double real, double imag, string imaginarySuffix)
        {
            if (imag == 0d)
            {
                return GetNumberText(real);
            }
            var imagText = GetNumberText(Math.Abs(imag));
            var result = (imagText == "1" ? string.Empty : imagText) + (string.IsNullOrEmpty(imaginarySuffix) ? "i" : imaginarySuffix);
            if (real == 0d)
            {
                return imag < 0d ? "-" + result : result;
            }
            return GetNumberText(real) + (imag < 0d ? "-" : "+") + result;
        }

        /// <summary>
        /// Returns the number with 15 digits. An exponent is only used if the number is longer than 21 characters without it.
        /// </summary>
        private static string GetNumberText(double number)
        {
            const int MaxLength = 21;
            var text = Math.Abs(number).ToString("G15", CultureInfo.InvariantCulture);
            var exponentIndex = text.IndexOf('E');
            if (exponentIndex > 0)
            {
                var exponent = int.Parse(text.Substring(exponentIndex + 1), CultureInfo.InvariantCulture);
                var digits = text.Substring(0, exponentIndex).Replace(".", string.Empty);
                if (exponent > 0 && exponent < MaxLength)
                {
                    text = digits.PadRight(exponent + 1, '0');
                }
                else if (exponent < 0 && digits.Length - exponent + 1 <= MaxLength)
                {
                    text = "0." + new string('0', -exponent - 1) + digits;
                }
            }
            var decimalSeparator = CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator;
            if (decimalSeparator != ".")
            {
                text = text.Replace(".", decimalSeparator);
            }
            return number < 0d ? "-" + text : text;
        }

        /// <summary>
        /// Returns the values of all arguments, including the cells in ranges. Omitted arguments are skipped.
        /// </summary>
        /// <param name="arguments">The function arguments</param>
        /// <param name="includeBlanks">If true, blank arguments are returned as null and the blank cells in a range as a single null</param>
        protected static IEnumerable<object> GetValues(IList<FunctionArgument> arguments, bool includeBlanks)
        {
            foreach (var argument in arguments)
            {
                if (argument.IsExcelRange)
                {
                    var range = argument.ValueAsRangeInfo;
                    var cellCount = 0;
                    foreach (var cell in range)
                    {
                        if (cell.Value != null)
                        {
                            cellCount++;
                            yield return cell.Value;
                        }
                    }
                    if (includeBlanks && cellCount < range.GetNCells())
                    {
                        yield return null;
                    }
                }
                else if (argument.Value != null || (includeBlanks && !argument.IsOmitted))
                {
                    yield return argument.Value;
                }
            }
        }

        /// <summary>
        /// Returns false if one number uses i and the other j.
        /// </summary>
        protected static bool TryCombineSuffixes(ref string imaginarySuffix, string otherSuffix)
        {
            if (string.IsNullOrEmpty(imaginarySuffix))
            {
                imaginarySuffix = otherSuffix;
            }
            return string.IsNullOrEmpty(otherSuffix) || imaginarySuffix == otherSuffix;
        }
    }
}
