/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/16/2026         EPPlus Software AB           Web font substitution in the html export
 *************************************************************************************************/
using OfficeOpenXml.Interfaces.Fonts;
using System;
using System.Collections.Generic;
using System.Text;

namespace OfficeOpenXml.Export.HtmlExport
{
    /// <summary>
    /// The font-family values written by the html export, see <see cref="HtmlExportSettings.SubstituteWebFonts"/>.
    /// One instance per export, so each font name is resolved once.
    /// </summary>
    internal sealed class HtmlWebFonts
    {
        private readonly ExcelWorkbook _workbook;
        private readonly bool _substitute;
        private readonly Dictionary<string, string> _cssValues = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        /// <param name="workbook">The workbook whose font configuration has the substitutes and fallback chains. Null writes font names as they are.</param>
        /// <param name="substitute">Whether fonts are substituted for the web, see <see cref="HtmlExportSettings.SubstituteWebFonts"/>.</param>
        internal HtmlWebFonts(ExcelWorkbook workbook, bool substitute)
        {
            _workbook = workbook;
            _substitute = substitute;
        }

        internal ExcelWorkbook Workbook => _workbook;
        internal bool Substitute => _substitute;

        /// <summary>
        /// The css font-family value for a font name: the font, or its web substitute when
        /// <see cref="Substitute"/> is true, followed by the fallback chain of that font and a generic
        /// family. For Aptos Narrow that is <c>Calibri, Carlito, Liberation Sans, Arial, Helvetica, sans-serif</c>
        /// with substitution and <c>Aptos Narrow, Carlito, Calibri, ..., sans-serif</c> without.
        /// The first name is the font of the workbook (or its substitute); the others are only used by
        /// a browser that does not have it.
        /// </summary>
        internal string GetCssFontFamily(string fontName)
        {
            if (string.IsNullOrEmpty(fontName) || _workbook == null)
            {
                return HtmlExportEncoder.CssFontFamily(fontName);
            }

            string value;
            if (_cssValues.TryGetValue(fontName, out value))
            {
                return value;
            }

            var engine = _workbook.RenderContext.FontEngine;
            var family = _substitute ? engine.GetFamilyForTarget(fontName, FontRenderTarget.Web) : fontName;
            var sb = new StringBuilder(HtmlExportEncoder.CssFontFamily(family));
            foreach (var fallback in engine.GetFallbackChain(family))
            {
                sb.Append(", ");
                sb.Append(HtmlExportEncoder.CssFontFamily(fallback));
            }
            sb.Append(", ");
            sb.Append(ToCss(engine.GetGenericFamilyByName(family)));

            value = sb.ToString();
            _cssValues[fontName] = value;
            return value;
        }

        private static string ToCss(GenericFontFamily generic)
        {
            switch (generic)
            {
                case GenericFontFamily.Serif:
                    return "serif";
                case GenericFontFamily.Monospace:
                    return "monospace";
                default:
                    return "sans-serif";
            }
        }
    }
}
