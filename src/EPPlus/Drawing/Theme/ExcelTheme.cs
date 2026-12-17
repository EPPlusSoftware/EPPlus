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
using System.Linq;
using System.Text;
using System.IO;
using System.Xml;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Utils;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Interfaces;
using OfficeOpenXml.Drawing.Style.Font;

namespace OfficeOpenXml.Drawing.Theme
{
    /// <summary>
    /// Defines a Theme within the package
    /// </summary>
    public class ExcelTheme : ExcelThemeBase
    {
        internal ExcelWorkbook _wb;
        /// <summary>
        /// The name of the theme
        /// </summary>
        public string Name
        {
            get
            {
                return GetXmlNodeString("@name");
            }
            set
            {
                SetXmlNodeString("@name", value);
            }
        }

        internal ExcelTheme(ExcelWorkbook workbook, ZipPackageRelationship rel)
            : base(workbook._package,workbook.NameSpaceManager, rel, "a:themeElements/")
        {
            _wb = workbook;
        }

        /// <summary>
        /// Creates a copy of the theme where the color, font and format schemes in the theme override replace the ones in the theme.
        /// Used when rendering a chart with a theme override. The copy is never saved to the package.
        /// </summary>
        internal ExcelTheme(ExcelWorkbook workbook, ExcelTheme theme, ExcelThemeBase themeOverride)
            : base(workbook._package, workbook.NameSpaceManager, CreateMergedThemeXml(theme, themeOverride), themeOverride.ThemeUri, themeOverride.Part, "a:themeElements/")
        {
            _wb = workbook;
        }

        private static XmlDocument CreateMergedThemeXml(ExcelTheme theme, ExcelThemeBase themeOverride)
        {
            var nsm = new XmlNamespaceManager(new NameTable());
            nsm.AddNamespace("a", ExcelPackage.schemaDrawings);

            var xml = (XmlDocument)theme.ThemeXml.CloneNode(true);
            var themeElements = xml.DocumentElement.SelectSingleNode("a:themeElements", nsm);
            if (themeElements == null) return xml;

            //The override has the schemes directly under the a:themeOverride element. Any scheme missing in the override is kept from the theme.
            foreach (var name in new[] { "a:clrScheme", "a:fontScheme", "a:fmtScheme" })
            {
                var overrideNode = themeOverride.ThemeXml.DocumentElement.SelectSingleNode(name, nsm);
                if (overrideNode == null) continue;

                var newNode = xml.ImportNode(overrideNode, true);
                var existingNode = themeElements.SelectSingleNode(name, nsm);
                if (existingNode == null)
                {
                    themeElements.AppendChild(newNode);
                }
                else
                {
                    themeElements.ReplaceChild(newNode, existingNode);
                }
            }
            return xml;
        }

        /// <summary>
        /// Returns the typeface for a theme font reference, such as +mn-lt for the minor latin font, or <paramref name="typeface"/> if it is not a reference.
        /// If the reference can not be resolved in this theme, for example a theme override that refers back to the theme font, the workbook theme is used.
        /// An empty typeface is returned unchanged, so the caller can apply its own default.
        /// </summary>
        internal string ResolveFontName(string typeface)
        {
            if (IsFontReference(typeface) == false)
            {
                return typeface;
            }
            var ret = GetFontByCode(typeface);
            if (IsFontReference(ret) && _wb != null)
            {
                ret = _wb.ThemeManager.GetOrCreateTheme().GetFontByCode(typeface);
            }
            return IsFontReference(ret) ? GetNormalStyleFontName() : ret;
        }

        /// <summary>
        /// The font of the workbook's Normal style, used when the theme has no latin major or minor font. Aptos Narrow if there is no Normal style font.
        /// </summary>
        private string GetNormalStyleFontName()
        {
            var name = _wb?.Styles?.GetNormalStyle()?.Style?.Font?.Name;
            return string.IsNullOrEmpty(name) ? "Aptos Narrow" : name;
        }

        private static bool IsFontReference(string typeface)
        {
            return string.IsNullOrWhiteSpace(typeface) == false && typeface.TrimStart()[0] == '+';
        }

        internal string GetFontByCode(string fontName)
        {
            string fontNameTheme;
            //Some files have spaces in the reference, for example "+ mn - lt".
            switch (fontName?.Replace(" ", ""))
            {
                case "+mj-lt":
                    fontNameTheme = FontScheme.MajorFont.FirstOrDefault(x=>(x as ExcelDrawingFontSpecial)?.Type==eFontType.Latin)?.Typeface ?? GetNormalStyleFontName();
                    break;
                case "+mn-lt":
                    fontNameTheme = FontScheme.MinorFont.FirstOrDefault(x => (x as ExcelDrawingFontSpecial)?.Type == eFontType.Latin)?.Typeface ?? GetNormalStyleFontName();
                    break;
                case "+mj-ea":
                    fontNameTheme = FontScheme.MajorFont.FirstOrDefault(x => (x as ExcelDrawingFontSpecial)?.Type == eFontType.EastAsian)?.Typeface;
                    if (string.IsNullOrEmpty(fontNameTheme)) return GetFontByCode("+mj-lt");
                    break;
                case "+mn-ea":
                    fontNameTheme = FontScheme.MinorFont.FirstOrDefault(x => (x as ExcelDrawingFontSpecial)?.Type == eFontType.EastAsian)?.Typeface;
                    if (string.IsNullOrEmpty(fontNameTheme)) return GetFontByCode("+mn-lt");
                    break;
                case "+mj-cs":
                    fontNameTheme = FontScheme.MajorFont.FirstOrDefault(x => (x as ExcelDrawingFontSpecial)?.Type == eFontType.Complex)?.Typeface;
                    if (string.IsNullOrEmpty(fontNameTheme)) return GetFontByCode("+mj-lt");
                    break;
                case "+mn-cs":
                    fontNameTheme = FontScheme.MinorFont.FirstOrDefault(x => (x as ExcelDrawingFontSpecial)?.Type == eFontType.Complex)?.Typeface;
                    if (string.IsNullOrEmpty(fontNameTheme)) return GetFontByCode("+mn-lt");
                    break;
                default:
                    return fontName;
            }
            return fontNameTheme;
        }
    }
}
