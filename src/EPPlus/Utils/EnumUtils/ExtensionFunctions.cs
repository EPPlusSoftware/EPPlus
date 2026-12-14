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
using OfficeOpenXml.FormulaParsing.Excel.Functions.Text;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;

namespace OfficeOpenXml.Utils.EnumUtils
{
    internal static class EnumExtensions
    {
        /// <summary>
        /// Returns the enum value with first char lower case
        /// </summary>
        /// <param name="enumValue"></param>
        /// <returns></returns>
        internal static string ToEnumString(this Enum enumValue)
        {
            var s = enumValue.ToString();
            return s.Substring(0, 1).ToLowerInvariant() + s.Substring(1);
        }
        /// <summary>
        /// Returns the enum value with first char lower case.
        /// </summary>
        /// <typeparam name="T"></typeparam>
        /// <param name="enumValue"></param>
        /// <param name="defaultValue"></param>
        /// <returns></returns>
        internal static string ToEnumString<T>(this Enum enumValue, T defaultValue) where T : Enum
        {
            if(enumValue.Equals(defaultValue))
            {
                return null;
            }
            var s = enumValue.ToString();
            return s.Substring(0, 1).ToLowerInvariant() + s.Substring(1);
        }
        /// <summary>
        /// Returns the enum value with first char lower case.
        /// </summary>
        /// <typeparam name="T"></typeparam>
        /// <param name="enumValue"></param>
        /// <param name="lookup"></param>
        /// <returns></returns>
        internal static string ToEnumString<T>(this Enum enumValue, Dictionary<T, string> lookup) where T : Enum
        {
            //if (enumValue.Equals(defaultValue))
            //{
            //    return null;
            //}
            if(lookup.TryGetValue((T)enumValue, out string v))
            {
                return v;
            }
            var s = enumValue.ToString();
            return s.Substring(0, 1).ToLowerInvariant() + s.Substring(1);
        }

        internal static T? ToEnum<T>(this string s) where T : struct
        {
            try
            {
                if (string.IsNullOrEmpty(s)) return null;
                if (!Enum.GetNames(typeof(T)).Any(x => x.Equals(s, StringComparison.OrdinalIgnoreCase)))
                {
                    return null;
                }
                return (T)Enum.Parse(typeof(T), s, true);
            }
            catch
            {
                return null;
            }
        }
        internal static T ToEnum<T>(this string s, T defaultValue, Dictionary<string, T> lookup) where T : struct
        {
            try
            {
                if (string.IsNullOrEmpty(s)) return defaultValue;
                if(lookup.TryGetValue(s, out T v))
                {
                    return v;
                }
                if (!Enum.GetNames(typeof(T)).Any(x => x.Equals(s, StringComparison.OrdinalIgnoreCase)))
                {
                    return defaultValue;
                }                
                return (T)Enum.Parse(typeof(T), s, true);
            }
            catch
            {
                return defaultValue;
            }
        }

        internal static T ToEnum<T>(this string s, T defaultValue) where T : struct
        {
            try
            {
                if (string.IsNullOrEmpty(s)) return defaultValue;
                return (T)Enum.Parse(typeof(T), s, true);
            }
            catch
            {
                return defaultValue;
            }
        }

        internal static string GetStringValueForXml(this bool boolValue)
        {
            return boolValue ? "1" : "0";
        }
        internal static bool IsInt(this string s)
        {
            return !s.Any(x => x < '0' && x > '9');
        }
        internal static string ToColorString(this Color color)
        {
            return (color.ToArgb() & 0xFFFFFF).ToString("X").PadLeft(6, '0');
        }
        internal static string GetXmlAttributeValue(this bool value, string attribute, bool? defaultValue)
        {
            if (value == defaultValue)
            {
                return "";
            }
            else
            {
                return $" {attribute}=\"{(value ? "1" : "0")}\"";
            }
        }
    }
}
