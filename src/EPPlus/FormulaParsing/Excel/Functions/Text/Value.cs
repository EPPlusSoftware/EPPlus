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
using System.Text;
using System.Text.RegularExpressions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.DateAndTime;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Metadata;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Text
{
    [FunctionMetadata(
        Category = ExcelFunctionCategory.Text,
        EPPlusVersion = "4",
        Description = "Converts a text string into a numeric value")]
    internal class Value : ExcelFunction
    {
        public Value(CultureInfo ci)
        {
            _cultureInfo = ci;
            _groupSeparator = _cultureInfo.NumberFormat.NumberGroupSeparator;
            _decimalSeparator = _cultureInfo.NumberFormat.NumberDecimalSeparator;
            _timeSeparator = _cultureInfo.DateTimeFormat.TimeSeparator;
            _shortTimePattern = _cultureInfo.DateTimeFormat.ShortTimePattern;
        }

        private readonly CultureInfo _cultureInfo;
        private readonly string _groupSeparator;
        private readonly string _decimalSeparator;
        private readonly string _timeSeparator;
        private readonly string _shortTimePattern;
        private readonly DateValue _dateValueFunc = new DateValue();
        private readonly TimeValue _timeValueFunc = new TimeValue();

        public override int ArgumentMinLength => 1;
        public override ExcelFunctionArrayBehaviour ArrayBehaviour => ExcelFunctionArrayBehaviour.FirstArgCouldBeARange;
        public override CompileResult Execute(IList<FunctionArgument> arguments, ParsingContext context)
        {
            var val = ArgToString(arguments, 0);
            double result = 0d;
            if (string.IsNullOrEmpty(val)) return CreateResult(result, DataType.Integer);
            val = val.TrimEnd(' ');
            bool isPercentage = false;
            if(val.EndsWith("%"))
            {
                val = val.TrimEnd('%');
                isPercentage = true;
            }
            if(val.StartsWith("(", StringComparison.OrdinalIgnoreCase) && val.EndsWith(")", StringComparison.OrdinalIgnoreCase))
            {
                var numCandidate = val.Substring(1, val.Length - 2);
                if(double.TryParse(numCandidate, NumberStyles.Any, _cultureInfo, out double tmp))
                {
                    val = "-" + numCandidate;
                }
            }
            if (Regex.IsMatch(val, $"^[\\d]*({Regex.Escape(_groupSeparator)}?[\\d]*)*?({Regex.Escape(_decimalSeparator)}[\\d]*)?[ ?% ?]?$", RegexOptions.Compiled))
            {
                result = double.Parse(val, _cultureInfo);
                return CreateResult(isPercentage ? result/100 : result, DataType.Decimal);
            }
            if (double.TryParse(val, NumberStyles.Float, _cultureInfo, out result))
            {
                return CreateResult(isPercentage ? result/100d : result, DataType.Decimal);
            }
            //Numbers with a currency symbol, for example "$1,000".
            if (!string.IsNullOrEmpty(_cultureInfo.NumberFormat.CurrencySymbol) && val.Contains(_cultureInfo.NumberFormat.CurrencySymbol)
                && double.TryParse(val, NumberStyles.Currency, _cultureInfo, out result))
            {
                return CreateResult(isPercentage ? result/100d : result, DataType.Decimal);
            }
            //A string with only digits and number separators, that is not a valid number, is not a date unless it contains the date separator, for example "1.2.3" in en-US.
            var dateSeparator = _cultureInfo.DateTimeFormat.DateSeparator;
            if (IsOnlyDigitsAndNumberSeparators(val) && (string.IsNullOrEmpty(dateSeparator) || !val.Contains(dateSeparator)))
            {
                return CreateResult(ExcelErrorValue.Create(eErrorType.Value), DataType.ExcelError);
            }
            var timeSeparator = Regex.Escape(_timeSeparator);
            if (Regex.IsMatch(val, @"^[\d]{1,2}" + timeSeparator + @"[\d]{2}(" + timeSeparator + @"[\d]{2})?$", RegexOptions.Compiled))
            {
                var timeResult = _timeValueFunc.Execute(val);
                if (timeResult.DataType == DataType.Date)
                {
                    return timeResult;
                }
            }
            var dateResult = _dateValueFunc.Execute(val);
            if (dateResult.DataType == DataType.Date)
            {
                return dateResult;
            }
            return CreateResult(ExcelErrorValue.Create(eErrorType.Value), DataType.ExcelError);
        }

        /// <summary>
        /// Returns true if the value is not empty and contains only digits, white space and the culture's decimal and group separators.
        /// </summary>
        private bool IsOnlyDigitsAndNumberSeparators(string val)
        {
            if (val.Length == 0) return false;
            var i = 0;
            while (i < val.Length)
            {
                var c = val[i];
                if (char.IsDigit(c) || char.IsWhiteSpace(c))
                {
                    i++;
                }
                else if (IsSeparatorAt(val, i, _decimalSeparator))
                {
                    i += _decimalSeparator.Length;
                }
                else if (IsSeparatorAt(val, i, _groupSeparator))
                {
                    i += _groupSeparator.Length;
                }
                else
                {
                    return false;
                }
            }
            return true;
        }

        private static bool IsSeparatorAt(string val, int index, string separator)
        {
            return !string.IsNullOrEmpty(separator) && string.CompareOrdinal(val, index, separator, 0, separator.Length) == 0;
        }
    }
}
