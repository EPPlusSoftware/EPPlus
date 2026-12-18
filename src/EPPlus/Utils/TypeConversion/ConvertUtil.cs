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
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.IO;
using OfficeOpenXml.Compatibility;
using System.Xml;
using OfficeOpenXml.FormulaParsing.Excel.Functions;
using OfficeOpenXml.FormulaParsing.Exceptions;
using OfficeOpenXml.FormulaParsing;
using OfficeOpenXml.FormulaParsing.Utilities;
using OfficeOpenXml.FormulaParsing.Excel.Operators;

namespace OfficeOpenXml.Utils.TypeConversion
{
    internal static class ConvertUtil
    {
        static class ParseArguments
        {
            public static NumberStyles Number = NumberStyles.Float | NumberStyles.AllowThousands;
            public static DateTimeStyles DateTime = DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeLocal;
        }
        internal static bool IsNumericOrDate(object candidate)
        {
            if (candidate == null) return false;
            var t = candidate.GetType();
            if (t.IsPrimitive) return true;
            return t == typeof(decimal) || t == typeof(DateTime) || t == typeof(TimeSpan);
        }
        internal static bool IsNumeric(object candidate)
        {
            if (candidate == null) return false;
            var t = candidate.GetType();
            if (t.IsPrimitive) return true;
            return t == typeof(decimal);
        }
        internal static bool IsExcelNumeric(object candidate)
        {
            if (candidate == null) return false;
            var t = candidate.GetType();
            if (t.IsPrimitive && t != typeof(bool)) return true;
            return t == typeof(decimal) || t == typeof(DateTime) || t == typeof(TimeSpan);
        }

        internal static bool IsNumericOrDate(object candidate, bool includeNumericString, bool includePercentageString)
        {
            if (IsNumericOrDate(candidate)) return true;
            if (candidate != null)
            {
                if (includeNumericString && TryParseNumericString(candidate.ToString(), out double d, CultureInfo.CurrentCulture))
                {
                    return true;
                }
                else if (includePercentageString && IsPercentageString(candidate.ToString()))
                {
                    return true;
                }
            }
            return false;
        }

        internal static bool IsPercentageString(string s)
        {
            if (string.IsNullOrEmpty(s)) return false;
            s = s.Trim();
            if (s.Trim().EndsWith("%"))
            {
                var tmp = s;
                int n = 0;
                while (tmp.Length > 0 && tmp.Last() == '%')
                {
                    tmp = tmp.Substring(0, tmp.Length - 1);
                    n++;
                    if (n > 1)
                    {
                        return false;
                    }
                }
                return double.TryParse(tmp, out double n2);
            }
            return false;
        }
        /// <summary>
        /// Tries to parse a double from the specified <paramref name="candidateString"/> which is expected to be a string value.
        /// </summary>
        /// <param name="candidateString">The string value.</param>
        /// <param name="numericValue">The double value parsed from the specified <paramref name="candidateString"/>.</param>
        /// <param name="cultureInfo">Other <see cref="CultureInfo"/> than Current culture</param>
        /// <returns>True if <paramref name="candidateString"/> could be parsed to a double; otherwise, false.</returns>        
        internal static bool TryParseNumericString(string candidateString, out double numericValue, CultureInfo cultureInfo = null)
        {
            if (!string.IsNullOrEmpty(candidateString))
            {
                return double.TryParse(candidateString, ParseArguments.Number, cultureInfo ?? CultureInfo.CurrentCulture, out numericValue);
            }
            numericValue = 0;
            return false;
        }

        internal static bool TryParsePercentageString(string s, out double numericValue, CultureInfo cultureInfo = null)
        {
            numericValue = 0;
            if (string.IsNullOrEmpty(s)) return false;
            s = s.Trim();
            if (s.Trim().EndsWith("%"))
            {
                var tmp = s;
                while (tmp.Length > 0 && tmp.Last() == '%')
                {
                    tmp = tmp.Substring(0, tmp.Length - 1);
                }
                if (TryParseNumericString(tmp, out numericValue, cultureInfo))
                {
                    numericValue /= 100d;
                    return true;
                }
            }
            return false;
        }

        /// <summary>
        /// Tries to parse a boolean value from the specificed <paramref name="candidateString"/>.
        /// </summary>
        /// <param name="candidateString">The value to check for boolean-ness.</param>
        /// <param name="result">The boolean value parsed from the specified <paramref name="candidateString"/>.</param>
        /// <returns>True if <paramref name="candidateString"/> could be parsed </returns>
        internal static bool TryParseBooleanString(string candidateString, out bool result)
        {
            if (!string.IsNullOrEmpty(candidateString))
            {
                if (candidateString == "-1" || candidateString == "1")
                {
                    result = true;
                    return true;
                }
                else if (candidateString == "0")
                {
                    result = false;
                    return true;
                }
                else
                {
                    return bool.TryParse(candidateString, out result);
                }
            }
            result = false;
            return false;
        }
        internal static bool ToBooleanString(string candidateString, bool defaultValue = false)
        {
            if (!string.IsNullOrEmpty(candidateString))
            {
                if (candidateString == "-1" || candidateString == "1")
                {
                    return true;
                }
                else if (candidateString == "0")
                {
                    return false;
                }
                else
                {
                    if (bool.TryParse(candidateString, out bool result))
                    {
                        return result;
                    }
                }
            }
            return defaultValue;
        }

        /// <summary>
        /// Tries to parse an int value from the specificed <paramref name="candidateString"/>.
        /// </summary>
        /// <param name="candidateString">The value to check for boolean-ness.</param>
        /// <param name="result">The boolean value parsed from the specified <paramref name="candidateString"/>.</param>
        /// <returns>True if <paramref name="candidateString"/> could be parsed </returns>
        internal static bool TryParseIntString(string candidateString, out int result)
        {
            if (!string.IsNullOrEmpty(candidateString))
                return int.TryParse(candidateString, out result);
            result = 0;
            return false;
        }
        internal static int? GetValueIntNull(string s)
        {
            if (string.IsNullOrEmpty(s)) return null;
            return int.Parse(s, CultureInfo.InvariantCulture);
        }
        internal static long? GetValueLongNull(string s)
        {
            if (string.IsNullOrEmpty(s)) return null;
            return long.Parse(s, CultureInfo.InvariantCulture);
        }
        /// <summary>
        /// Tries to parse a <see cref="DateTime"/> from the specified <paramref name="candidateString"/> which is expected to be a string value.
        /// </summary>
        /// <param name="candidateString">The string value.</param>
        /// <param name="result">The double value parsed from the specified <paramref name="candidateString"/>.</param>
        /// <returns>True if <paramref name="candidateString"/> could be parsed to a double; otherwise, false.</returns>
        internal static bool TryParseDateString(string candidateString, out DateTime result)
        {
            if (!string.IsNullOrEmpty(candidateString))
            {
                return DateTime.TryParse(candidateString, CultureInfo.CurrentCulture, ParseArguments.DateTime, out result);
            }
            result = DateTime.MinValue;
            return false;
        }
        /// <summary>
        /// Convert an object value to a double 
        /// </summary>
        /// <param name="v"></param>
        /// <param name="ignoreBool"></param>
        /// <param name="retNaN">Return NaN if invalid double otherwise 0</param>
        /// <returns></returns>
        internal static double GetValueDouble(object v, bool ignoreBool = false, bool retNaN = false)
        {
            double d;
            try
            {
                if (ignoreBool && v is bool)
                {
                    return 0;
                }
                if (IsNumericOrDate(v))
                {
                    if (v is DateTime)
                    {
                        d = ((DateTime)v).ToOADate();
                    }
                    else if (v is TimeSpan)
                    {
                        d = DateTime.FromOADate(0).Add((TimeSpan)v).ToOADate();
                    }
                    else
                    {
                        d = Convert.ToDouble(v, CultureInfo.InvariantCulture);
                    }
                }
                else
                {
                    if (v is KahanSum ks)
                    {
                        d = ks.Get();
                    }
                    else
                    {
                        d = retNaN ? double.NaN : 0;
                    }
                }
            }

            catch
            {
                d = retNaN ? double.NaN : 0;
            }
            return d;
        }

        internal static double GetValueDouble(object v, bool ignoreBool, bool retNaN, bool includeStrings)
        {
            double d;
            try
            {
                if (ignoreBool && v is bool)
                {
                    return 0;
                }
                if (IsNumericOrDate(v))
                {
                    if (v is DateTime)
                    {
                        d = ((DateTime)v).ToOADate();
                    }
                    else if (v is TimeSpan)
                    {
                        d = DateTime.FromOADate(0).Add((TimeSpan)v).ToOADate();
                    }
                    else
                    {
                        d = Convert.ToDouble(v, CultureInfo.InvariantCulture);
                    }
                }
                else if (includeStrings && v != null)
                {
                    if (TryParseNumericString(v.ToString(), out double val, CultureInfo.CurrentCulture))
                    {
                        d = val;
                    }
                    else if (TryParsePercentageString(v.ToString(), out double percentage, CultureInfo.CurrentCulture))
                    {
                        d = percentage;
                    }
                    else
                    {
                        d = retNaN ? double.NaN : 0;
                    }
                }
                else
                {
                    d = retNaN ? double.NaN : 0;
                }
            }

            catch
            {
                d = retNaN ? double.NaN : 0;
            }
            return d;
        }
        internal static bool? GetValueBool(object v)
        {
            if (v is IRangeInfo)
            {
                var r = ((IRangeInfo)v).FirstOrDefault();
                v = r == null ? null : r.Value;
            }
            if (v == null) return false;
            if (v is bool) return (bool)v;
            if (v.IsNumeric()) return Convert.ToBoolean(v);
            bool result;
            if (bool.TryParse(v.ToString(), out result))
            {
                return result;
            }
            return null;
        }
        internal static DateTime? GetValueDate(object v)
        {
            if (v is DateTime d)
            {
                return d;
            }
            else
            {
                try
                {
                    if (IsNumericOrDate(v))
                    {
                        var n = GetValueDouble(v);
                        if (double.IsNaN(n))
                        {
                            return null;
                        }
                        else
                        {
                            return DateTime.FromOADate(n);
                        }
                    }
                }
                catch
                {
                    return null;
                }
            }
            return null;
        }
        internal static string ExcelEscapeString(string s)
        {
            return s.Replace("&", "&amp;").
                     Replace("<", "&lt;").
                     Replace(">", "&gt;");
        }
        internal static string HtmlEscapeString(string s)
        {
            return s.Replace("&", "&amp;").
                     Replace("<", "&lt;").
                     Replace(">", "&gt;").
                     Replace("\"", "&quot;").
                     Replace("'", "&#39;");
        }
        /// <summary>
        /// Return true if preserve space attribute is set.
        /// </summary>
        /// <param name="sw"></param>
        /// <param name="t"></param>
        /// <returns></returns>
        internal static void ExcelEncodeString(StreamWriter sw, string t)
        {
            if (Regex.IsMatch(t, "(_x[0-9A-Fa-f]{4,4}_)"))
            {
                var match = Regex.Match(t, "(_x[0-9A-Fa-f]{4,4}_)");
                int indexAdd = 0;
                while (match.Success)
                {
                    t = t.Insert(match.Index + indexAdd, "_x005F");
                    indexAdd += 6;
                    match = match.NextMatch();
                }
            }
            for (int i = 0; i < t.Length; i++)
            {
                if (t[i] <= 0x1f && t[i] != '\t' && t[i] != '\n' && t[i] != '\r') //Not Tab, CR or LF
                {
                    sw.Write("_x00{0}_", (t[i] < 0xf ? "0" : "") + ((int)t[i]).ToString("X"));
                }
                else if (t[i] > 0xFFFD)
                {
                    sw.Write($"_x{((int)t[i]).ToString("X")}_");
                }
                else
                {
                    sw.Write(t[i]);
                }
            }

        }
        /// <summary>
        /// Return true if preserve space attribute is set.
        /// </summary>
        /// <param name="sb"></param>
        /// <param name="t"></param>
        /// <param name="encodeTabLF"></param>
        /// <returns></returns>
        internal static void ExcelEncodeString(StringBuilder sb, string t, bool encodeTabLF = false)
        {
            if (Regex.IsMatch(t, "(_x[0-9A-Fa-f]{4,4}_)"))
            {
                var matches = Regex.Matches(t, "(_x[0-9A-Fa-f]{4,4})");
                int indexAdd = 0;
                foreach (Match m in matches)
                {
                    t = t.Insert(m.Index + indexAdd, "_x005F");
                    indexAdd += 6;
                }
            }
            for (int i = 0; i < t.Length; i++)
            {
                if (t[i] <= 0x1f &&
                    (t[i] != '\n' && t[i] != '\r' && t[i] != '\t' && encodeTabLF == false ||  //Not Tab, CR or LF
                    encodeTabLF))
                {
                    sb.AppendFormat("_x00{0}_", (t[i] <= 0xf ? "0" : "") + ((int)t[i]).ToString("X"));
                }
                else if (t[i] > 0xFFFD)
                {
                    sb.Append($"_x{((int)t[i]).ToString("X")}_");
                }
                else
                {
                    sb.Append(t[i]);
                }
            }
        }
        internal static string ExcelEscapeAndEncodeString(string t, bool crLfEncode = true)
        {
            if (string.IsNullOrEmpty(t))
            {
                return t;
            }
            return ExcelEncodeString(ExcelEscapeString(t), crLfEncode);
        }
        /// <summary>
        /// Return true if preserve space attribute is set.
        /// </summary>
        /// <param name="t"></param>
        /// <param name="crLfEncode"></param>
        /// <returns></returns>
        internal static string ExcelEncodeString(string t, bool crLfEncode = true)
        {
            StringBuilder sb = new StringBuilder();
            t = t.Replace("\r\n", "\n"); //For some reason can't table name have cr in them. Replace with nl
            ExcelEncodeString(sb, t, crLfEncode);
            return sb.ToString();
        }
        internal static string ExcelDecodeString(string t)
        {
            if (string.IsNullOrEmpty(t)) return t;
            var ret = new StringBuilder();

            var ix = 0;
            for (var i = 0; i < t.Length; i++)
            {
                var c = t[i];
                if (c == '\r')
                {
                    ret.Append('\n');
                    if (i + 1 < t.Length && t[i + 1] == '\n')
                    {
                        i++;
                    }
                }
                else
                {
                    if (Matches(c, ref ix))
                    {
                        if (ix == 7)
                        {
                            var encoded = t.Substring(i - 4, 4);
                            ret.Append((char)int.Parse(encoded, NumberStyles.AllowHexSpecifier));
                            ix = 0;
                        }
                    }
                    else
                    {
                        if (ix > 0)
                        {
                            //If two underscores in a row the last one should count as potentially in matches
                            if (c == '_' && ix == 1)
                            {
                                ret.Append(t.Substring(i - ix, ix));
                            }
                            else
                            {
                            ret.Append(t.Substring(i - ix, ix + 1));
                                ix = 0;
                            }
                        }
                        else
                        {
                            ret.Append(c);
                        }
                    }
                }
            }

            if (ix > 0)
            {
                ret.Append(t.Substring(t.Length - ix, ix));
            }

            return ret.ToString();
        }

        private static bool Matches(char c, ref int ix)
        {
            if (ix == 0 && c == '_' ||
               ix == 1 && c == 'x' ||
               ix >= 2 && ix <= 5 && (c >= '0' && c <= '9' || c >= 'A' && c <= 'F' || c >= 'a' && c <= 'f') ||
               c == '_' && ix == 6)
            {
                ix++;
                return true;
            }
            else
            {
                return false;
            }
        }

        private static TimeSpan GetTimespanTicks(DateTime dt)
        {
            var startDate = DateTime.FromOADate(0);
            long ticks = dt.Ticks;
            if(dt.Ticks > startDate.Date.Ticks)
            {
                ticks = dt.Ticks - startDate.Ticks;
            }
            return new TimeSpan(ticks);
        }

        /// <summary>
        ///     Convert cell value to desired type, including nullable structs.
        ///     When converting blank string to nullable struct (e.g. ' ' to int?) null is returned.
        ///     When attempted conversion fails exception is passed through.
        /// </summary>
        /// <typeparam name="T">
        ///     The type to convert to.
        /// </typeparam>
        /// <returns>
        ///     The <paramref name="value"/> converted to <typeparamref name="T"/>.
        /// </returns>
        /// <remarks>
        ///     If input is string, parsing is performed for output types of DateTime and TimeSpan, which if fails throws <see cref="FormatException"/>.
        ///     Another special case for output types of DateTime and TimeSpan is when input is double, in which case <see cref="DateTime.FromOADate"/>
        ///     is used for conversion. This special case does not work through other types convertible to double (e.g. integer or string with number).
        ///     In all other cases 'direct' conversion <see cref="Convert.ChangeType(object, Type)"/> is performed.
        /// </remarks>
        /// <exception cref="FormatException">
        ///     <paramref name="value"/> is string and its format is invalid for conversion (parsing fails)
        /// </exception>
        /// <exception cref="InvalidCastException">
        ///     <paramref name="value"/> is not string and direct conversion fails
        /// </exception>
        public static T GetTypedCellValue<T>(object value)
        {
            return GetTypedCellValueInner<T>(value, false);
        }
        internal static T GetTypedCellValueInner<T>(object value, bool returnDefaultIfException)
        {
            var conversion = new TypeConvertUtil<T>(value);

            if (value == null || (conversion.ReturnType.IsNullable && conversion.Value.IsEmptyString))
            {
                return default;
            }
            else if (value.GetType() == conversion.ReturnType.Type)
            {
                return (T)value;
            }
            else if ((conversion.Value.IsString || conversion.Value.IsNumeric) && conversion.ReturnType.IsNumeric)
            {
                return (T)conversion.ConvertToReturnType();
            }
            else if (conversion.ReturnType.IsDateTime)
            {
                DateTime? dt = null;
                if (conversion.TryGetDateTime(out object returnDate))
                {
                    dt = (DateTime)returnDate;
                }
#if (NET8_0_OR_GREATER)
                else if (value is DateOnly dateOnly)
                {
                    dt = dateOnly.ToDateTime(TimeOnly.MinValue);
                }

                if (conversion.ReturnType.Type == typeof(DateOnly))
                {
                    if (dt.HasValue)
                    {
                        return (T)(object)DateOnly.FromDateTime(dt.Value);
                    }
                    else
                    {
                        return (T)(object)DateOnly.FromDateTime((DateTime)value);
                    }
                }
#endif
                if (dt != null)
                {
                    return (T)(object)dt;
                }
            }
            else if (conversion.ReturnType.IsTimeSpan)
            {
                TimeSpan? ts = null;
                if (value is DateTime dt)
                {
                    ts = GetTimespanTicks(dt);
                }
#if (NET8_0_OR_GREATER)
                else if (value is TimeOnly timeOnly)
                {
                    ts = timeOnly.ToTimeSpan();
                }
                else if (value is DateOnly dateOnly)
                {
                    ts = GetTimespanTicks(dateOnly.ToDateTime(TimeOnly.MinValue));
                }
#endif
                else if (conversion.TryGetTimeSpan(out object tso))
                {
                    ts = (TimeSpan)tso;
                }

#if (NET8_0_OR_GREATER)
                if (conversion.ReturnType.Type == typeof(TimeOnly))
                {
                    if (ts.HasValue == false && value is TimeSpan tsc)
                    {
                        ts = tsc;
                    }
                    return (T)(object)TimeOnly.FromTimeSpan(new TimeSpan(ts.Value.Ticks - ts.Value.Days*TimeSpan.TicksPerDay));
                }
#endif
                if (ts.HasValue)
                {
                    return (T)(object)ts;
                }
            }
            if (returnDefaultIfException)
            {
                try
                {
                    return (T)Convert.ChangeType(value, conversion.ReturnType.Type);
                }
                catch
                {
                    return default;
                }
            }
            else
            {
                if (value is IConvertible)
                {
                    return (T)Convert.ChangeType(value, conversion.ReturnType.Type);
                }
                else
                {
                    if (conversion.ReturnType.Type == typeof(object))
                    {
                        return (T)value;
                    }
                    else
                    {
                        return default;
                    }
                }
            }
        }
        internal static string GetValueForXml(object v, bool date1904)
        {
            string s;
            try
            {
                if (IsDate(v, out DateTime dt))
                {
                    double sdv = dt.ToOADate();

                    if (date1904)
                    {
                        sdv -= ExcelWorkbook.date1904Offset;
                    }

                    s = sdv.ToString(CultureInfo.InvariantCulture);
                }
                else if (IsTimeSpan(v, out TimeSpan ts))
                {
                    s = ((double)ts.Ticks / TimeSpan.TicksPerDay).ToString(CultureInfo.InvariantCulture);
                }
                else if (TypeCompat.IsPrimitive(v) || v is double || v is decimal)
                {
                    if (v is double d)
                    {
                        if (double.IsNaN(d))
                        {
                            s = "";
                        }
                        else if (double.IsInfinity(d))
                        {
                            s = "#NUM!";
                        }
                        else
                        {
                            s = d.ToString("R15", CultureInfo.InvariantCulture);
                        }
                    }
                    else if (v is float f)
                    {
                        if (float.IsNaN(f))
                        {
                            s = "";
                        }
                        else if (float.IsInfinity(f))
                        {
                            s = "#NUM!";

                        }
                        else
                        {
                            s = f.ToString("R15", CultureInfo.InvariantCulture);
                        }
                    }
                    else
                    {
                        s = Convert.ToDouble(v, CultureInfo.InvariantCulture).ToString("R15", CultureInfo.InvariantCulture);
                    }
                }
                else
                {
                    s = v.ToString();
                }
            }

            catch
            {
                s = "0";
            }
            return s;
        }
        private static bool IsDate(object v, out DateTime date)
        {
            if (v is DateTime dt)
            {
                date = dt;
                return true;
            }
#if (NET6_0_OR_GREATER)
            if (v is DateOnly dto)
            {
                date = dto.ToDateTime(TimeOnly.MinValue);
                return true;
            }
#endif
            date = default;
            return false;
        }
        private static bool IsTimeSpan(object v, out TimeSpan timeSpan)
        {
            if (v is TimeSpan ts)
            {
                timeSpan = ts;
                return true;
            }
#if (NET6_0_OR_GREATER)
            if (v is TimeOnly to)
            {
                timeSpan = to.ToTimeSpan();
                return true;
            }
#endif
            timeSpan = default;
            return false;
        }


        internal static string CropString(string s, int maxLength)
        {
            if (s == null) return s;
            return s.Length > maxLength ? s.Substring(0, maxLength) : s;
        }
        internal static object GetValueFromType(XmlReader xr, string type, int styleId, ExcelWorkbook workbook)
        {
            if (type == "s")
            {
                var s = xr.ReadElementContentAsString();
                if (int.TryParse(s, out int sId))
                {
                    return sId;
                }
                return s;
            }
            else if (type == "str")
            {
                return ExcelDecodeString(xr.ReadElementContentAsString());
            }
            else if (type == "b")
            {
                return xr.ReadElementContentAsString() != "0";
            }
            else if (type == "e")
            {
                var v = xr.ReadElementContentAsString();
                return ExcelErrorValue.Parse(_invariantTextInfo.ToUpper(v));
            }
            else
            {
                string v = xr.ReadElementContentAsString();
                var nf = workbook.Styles.CellXfs[styleId].NumberFormatId;
                if (nf >= 14 && nf <= 22 || nf >= 45 && nf <= 47)
                {
                    if (double.TryParse(v, NumberStyles.Any, CultureInfo.InvariantCulture, out double res))
                    {
                        if (workbook.Date1904)
                        {
                            res += ExcelWorkbook.date1904Offset;
                        }
                        if (res >= -657435.0 && res < 2958465.9999999)
                        {
                            return DateTime.FromOADate(res);
                        }
                        else
                        {
                            return res;
                        }
                    }
                    else
                    {
                        return v;
                    }
                }
                else
                {
                    if (double.TryParse(v, NumberStyles.Any, CultureInfo.InvariantCulture, out double d))
                    {
                        return d;
                    }
                    else
                    {
                        return double.NaN;
                    }
                }
            }
        }
        internal static string GetCellType(object v, bool allowStr = false)
        {
            if (v is bool)
            {
                return " t=\"b\"";
            }
            else if (v is double d && double.IsInfinity(d) ||
                     v is float f && double.IsInfinity(f) ||
                     v is ExcelErrorValue)
            {
                return " t=\"e\"";
            }
            else if (allowStr && v != null && !IsNumericOrDateDatatype(v))
            {
                return " t=\"str\"";
            }
            else
            {
                return "";
            }
        }
        internal static bool IsNumericOrDateDatatype(object v)
        {
#if (NET6_0_OR_GREATER)
            return (TypeCompat.IsPrimitive(v) || v is double || v is decimal || v is DateTime || v is TimeSpan || v is DateOnly || v is TimeOnly) && v is not char;
#else
            return (TypeCompat.IsPrimitive(v) || v is double || v is decimal || v is DateTime || v is TimeSpan) && !(v is char);
#endif
        }

        internal static string ParseXmlString(this string xmlString)
        {
            //Remove start and end "
            xmlString = xmlString.Substring(1, xmlString.Length - 2);

            xmlString = ExcelDecodeString(xmlString);

            //Unescape string
            xmlString = xmlString.Replace("\"\"", "\"");
            return xmlString;
        }

        internal static int ParseInt(object obj, RoundingMethod roundingMethod)
        {
            int result;
            if (obj is IRangeInfo)
            {
                var r = ((IRangeInfo)obj).FirstOrDefault();
                return r == null ? 0 : ConvertToInt(r.ValueDouble, roundingMethod);
            }
            var objType = obj.GetType();
            if (objType == typeof(int))
            {
                return (int)obj;
            }
            if (objType == typeof(double) || objType == typeof(decimal) || objType == typeof(bool))
            {
                return ConvertToInt(obj, roundingMethod);
            }
            if (!int.TryParse(obj.ToString(), out result))
            {
                throw new ExcelErrorValueException(ExcelErrorValue.Create(eErrorType.Value));
            }
            return result;
        }

        private static int ConvertToInt(object obj, RoundingMethod roundingMethod)
        {
            var objType = obj.GetType();
            if (roundingMethod == RoundingMethod.Convert)
            {
                return Convert.ToInt32(obj);
            }
            else if (roundingMethod == RoundingMethod.Truncate)
            {
                if (objType == typeof(decimal))
                {
                    return Convert.ToInt32(Math.Truncate((decimal)obj));
                }
                return Convert.ToInt32(Math.Truncate(Convert.ToDouble(obj)));
            }
            else if (objType == typeof(double))
            {
                return Convert.ToInt32(Math.Floor((double)obj));
            }
            else
            {
                return Convert.ToInt32(Math.Floor(Convert.ToDecimal(obj)));
            }
        }
        /// <summary>
        /// Handles the issue with Excel having the incorrect values before 1900-03-01. Excel has 1900-02-29 as a valid value, but it does not exists in the calendar. Dates between 1900-02-28 and 1900-01-01 shuld be subtracted added 1 to the value. 0 in Excel is 1900-01-00 which is not valid in .NET. 
        /// </summary>
        /// <param name="d"></param>
        /// <returns></returns>
        internal static DateTime FromOADateExcel(double d)
        {
            if (d < 0)
            {
                return DateTime.MinValue;
            }
            else if (d < 60)
            {
                d++;
            }
            return DateTime.FromOADate(d);
        }

        #region internal cache objects
        internal static TextInfo _invariantTextInfo = CultureInfo.InvariantCulture.TextInfo;
        internal static CompareInfo _invariantCompareInfo = CompareInfo.GetCompareInfo(CultureInfo.InvariantCulture.Name);  //TODO:Check that it works
        #endregion
    }
}
