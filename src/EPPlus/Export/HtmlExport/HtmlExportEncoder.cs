/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/08/2026         EPPlus Software AB           Encode workbook data in html/css export (GHSA-jxpr-x56x-3cv5)
 *************************************************************************************************/
using System.Globalization;
using System.Text;

namespace OfficeOpenXml.Export.HtmlExport
{
    /// <summary>
    /// Encodes strings that originate from the workbook before they are written to html or css.
    /// </summary>
    internal static class HtmlExportEncoder
    {
        /// <summary>
        /// Encodes a string for use as html element content or as a quoted html attribute value.
        /// </summary>
        internal static string HtmlEncode(string s)
        {
            if (string.IsNullOrEmpty(s) || NeedsHtmlEncoding(s) == false)
            {
                return s;
            }

            var sb = new StringBuilder(s.Length + 16);
            foreach (var c in s)
            {
                switch (c)
                {
                    case '&':
                        sb.Append("&amp;");
                        break;
                    case '<':
                        sb.Append("&lt;");
                        break;
                    case '>':
                        sb.Append("&gt;");
                        break;
                    case '"':
                        sb.Append("&quot;");
                        break;
                    case '\'':
                        sb.Append("&#39;");
                        break;
                    default:
                        sb.Append(c);
                        break;
                }
            }
            return sb.ToString();
        }

        private static bool NeedsHtmlEncoding(string s)
        {
            foreach (var c in s)
            {
                if (c == '&' || c == '<' || c == '>' || c == '"' || c == '\'')
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>
        /// Returns a font name as a css font-family value.
        /// Ordinary font names are returned unchanged. Any other name is returned as a quoted css string
        /// where every character that is not a letter, a digit or a space is css-escaped, so the value can
        /// never end the declaration, the rule, a style attribute or a style element.
        /// </summary>
        internal static string CssFontFamily(string fontName)
        {
            if (string.IsNullOrEmpty(fontName) || IsPlainFontName(fontName))
            {
                return fontName;
            }

            var sb = new StringBuilder(fontName.Length + 16);
            sb.Append('\'');
            for (int i = 0; i < fontName.Length; i++)
            {
                var c = fontName[i];
                if (char.IsLetterOrDigit(c) || c == ' ')
                {
                    sb.Append(c);
                    continue;
                }

                int codePoint = c;
                if (char.IsHighSurrogate(c) && i + 1 < fontName.Length && char.IsLowSurrogate(fontName[i + 1]))
                {
                    codePoint = char.ConvertToUtf32(c, fontName[i + 1]);
                    i++;
                }
                else if (char.IsSurrogate(c))
                {
                    codePoint = 0xFFFD;
                }
                sb.Append('\\');
                sb.Append(codePoint.ToString("x", CultureInfo.InvariantCulture));
                sb.Append(' ');
            }
            sb.Append('\'');
            return sb.ToString();
        }

        private static bool IsPlainFontName(string fontName)
        {
            foreach (var c in fontName)
            {
                if (char.IsLetterOrDigit(c) == false && c != ' ' && c != '-' && c != '_')
                {
                    return false;
                }
            }
            return true;
        }
    }
}
