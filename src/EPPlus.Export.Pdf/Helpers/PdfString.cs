/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  27/11/2025         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using System.Globalization;

namespace EPPlus.Export.Pdf.Helpers
{
    internal static class PdfString
    {
        /// <summary>
        /// Returns the value formated for use in pdf document.
        /// </summary>
        /// <param name="val">Value to turn into a string.</param>
        /// <returns>The value repsented as a string.</returns>
        internal static string ToPdfString(this double val)
        {
            return val.ToString(CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Returns the value formated for use in pdf document.
        /// </summary>
        /// <param name="val">Value to turn into a string.</param>
        /// <returns>The value repsented as a string with 4 decimals.</returns>
        internal static string ToPdfStringF4(this double val)
        {
            return val.ToString("F4", CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Returns the value formated for use in pdf document.
        /// </summary>
        /// <param name="val">Value to turn into a string.</param>
        /// <returns>The value repsented as a string with no decimals.</returns>
        internal static string ToPdfStringF0(this double val)
        {
            return val.ToString("F0", CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Returns the value formated for use in pdf document.
        /// </summary>
        /// <param name="val">Value to turn into a string.</param>
        /// <returns>The value repsented as a string with no decimals.</returns>
        internal static string ToPdfStringF0(this int val)
        {
            return val.ToString("F0", CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Returns the value formated for use in pdf document.
        /// </summary>
        /// <param name="val">Value to turn into a string.</param>
        /// <returns>The value repsented as a string with no decimals.</returns>
        internal static string ToPdfStringF0(this int? val)
        {
            int v = val ?? 0;
            if (val == null)
                return string.Empty;
            return v.ToString("F0", CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Returns the value formated for use in pdf document.
        /// </summary>
        /// <param name="val">Value to turn into a string.</param>
        /// <returns>The value repsented as a string with no decimals.</returns>
        internal static string ToPdfStringF0(this long val)
        {
            return val.ToString("F0", CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Returns the value escaped and wrapped in parentheses as a PDF literal string (escaping '(', ')' and '\'), for use in places such as a link annotation's URI.
        /// </summary>
        /// <param name="val">The text to encode, for example a hyperlink URI.</param>
        /// <returns>The value as an escaped PDF literal string.</returns>
        internal static string ToPdfLiteral(this string s)
        {
            if (s == null) return "()";
            var sb = new System.Text.StringBuilder(s.Length + 2);
            sb.Append('(');
            foreach (char c in s)
            {
                if (c == '(' || c == ')' || c == '\\') sb.Append('\\');
                if (c == '\r') { sb.Append("\\r"); continue; }
                if (c == '\n') { sb.Append("\\n"); continue; }
                sb.Append(c);
            }
            sb.Append(')');
            return sb.ToString();
        }

        internal static string ToPdfTextString(this string val)
        {
            if (string.IsNullOrEmpty(val)) return "()";
            var sb = new System.Text.StringBuilder(val.Length * 4 + 6);
            sb.Append("<FEFF");
            foreach (char c in val) sb.Append(((int)c).ToString("X4"));  // char = UTF-16 code unit
            sb.Append('>');
            return sb.ToString();
        }

        /// <summary>
        /// Escapes a string for use as the body of a PDF name object (the part after '/'),
        /// per the PDF spec: any character outside the regular set 0x21–0x7E, any of the
        /// delimiters ()&lt;&gt;[]{}/% , and '#' itself are written as '#' followed by two hex
        /// digits (UTF-8 bytes for non-ASCII). Leaves ordinary names (e.g. "ABCDEF+ArialMT")
        /// byte-for-byte unchanged.
        /// </summary>
        internal static string ToPdfName(this string s)
        {
            if (string.IsNullOrEmpty(s)) return string.Empty;
            var sb = new System.Text.StringBuilder(s.Length + 8);
            foreach (byte b in System.Text.Encoding.UTF8.GetBytes(s))
            {
                bool regular = b >= 0x21 && b <= 0x7E &&
                               b != '(' && b != ')' && b != '<' && b != '>' &&
                               b != '[' && b != ']' && b != '{' && b != '}' &&
                               b != '/' && b != '%' && b != '#';
                if (regular) sb.Append((char)b);
                else { sb.Append('#'); sb.Append(((int)b).ToString("X2")); }
            }
            return sb.ToString();
        }

        /// <summary>
        /// True if a hyperlink URI uses an active-content scheme that should never be turned into
        /// a PDF URI action (javascript:, vbscript:, data:, file:, about:). Whitespace and control
        /// characters are stripped first so "java\tscript:" / " javascript:" can't slip past.
        /// Relative URIs and ordinary web/mail schemes are treated as safe.
        /// </summary>
        internal static bool IsDangerousUriScheme(string uri)
        {
            if (string.IsNullOrEmpty(uri)) return false;

            // Normalize: percent-decode one level, then drop spaces + control chars, so
            // "java\tscript:", " javascript:", "java%73cript:" and "javascript%3A..."
            // all resolve to their real scheme before the blocklist check below.
            var sb = new System.Text.StringBuilder(uri.Length);
            for (int i = 0; i < uri.Length; i++)
            {
                char c = uri[i];
                if (c == '%' && i + 2 < uri.Length && IsHex(uri[i + 1]) && IsHex(uri[i + 2]))
                {
                    c = (char)((HexVal(uri[i + 1]) << 4) | HexVal(uri[i + 2]));
                    i += 2;
                }
                if (c > ' ') sb.Append(c);   // drop spaces + control chars
            }
            string norm = sb.ToString();

            int colon = norm.IndexOf(':');
            if (colon <= 0) return false;                        // no scheme (relative) -> safe
            for (int i = 0; i < colon; i++)
            {
                char c = norm[i];
                bool schemeChar = (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') ||
                                  (i > 0 && ((c >= '0' && c <= '9') || c == '+' || c == '-' || c == '.'));
                if (!schemeChar) return false;                   // not a real scheme -> leave as-is
            }
            switch (norm.Substring(0, colon).ToLowerInvariant())
            {
                case "javascript":
                case "vbscript":
                case "data":
                case "file":
                case "about":
                    return true;
                default:
                    return false;
            }
        }

        private static bool IsHex(char c) =>
            (c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F');

        private static int HexVal(char c) =>
            c <= '9' ? c - '0' : (char.ToLowerInvariant(c) - 'a' + 10);
    }
}
