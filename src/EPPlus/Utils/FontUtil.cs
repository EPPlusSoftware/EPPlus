

using OfficeOpenXml.Interfaces.Drawing.Text;

namespace OfficeOpenXml.Utils
{
    internal class FontUtil
    {
        internal static MeasurementFont GetMeasureFont(string latinFont, string complexFont, string eastAsianFont, float size, MeasurementFontStyles style, ExcelPackage pck, bool SetDefault=true)
        {
            var mf = new MeasurementFont()
            {
                FontFamily = string.IsNullOrEmpty(latinFont) ? complexFont : latinFont,
                Size = size,
                Style = style
            };
            if (string.IsNullOrEmpty(mf.FontFamily))
            {
                mf.FontFamily = eastAsianFont;
            }

            mf.FontFamily = pck.Workbook.ThemeManager.GetOrCreateTheme().ResolveFontName(mf.FontFamily);

            if (string.IsNullOrEmpty(mf.FontFamily) || mf.Size <= 0 || float.IsNaN(mf.Size))
            {
                var ns = pck.Workbook.Styles.GetNormalStyle();
                if (string.IsNullOrEmpty(mf.FontFamily))
                {
                    if (ns == null || string.IsNullOrEmpty(ns.Style.Font.Name))
                    {
                        mf.FontFamily = "Aptos Narrow";
                    }
                    else
                    {
                        mf.FontFamily = ns.Style.Font.Name;
                    }
                }

                if (SetDefault && (mf.Size <= 0 || double.IsNaN(mf.Size)))
                {
                    mf.Size = ns.Style.Font.Size;
                }
            }

            return mf;

        }
    }
}
