/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  23/11/2026         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using OfficeOpenXml.Interfaces.Fonts;

namespace EPPlus.DrawingRenderer.Svg
{
    /// <summary>
    /// Options for rendering drawings to svg.
    /// </summary>
    public class SvgRenderOptions
    {
        /// <summary>
        /// The width in pixels to lay out the drawing for, instead of the width of the drawing.
        /// Titles, labels and legends are placed for this size. The drawing in the workbook is not changed.
        /// To set the size the svg is displayed at, use <see cref="SvgSize"/>.
        /// </summary>
        public int? Width { get; set; }
        /// <summary>
        /// The height in pixels to lay out the drawing for, instead of the height of the drawing.
        /// Titles, labels and legends are placed for this size. The drawing in the workbook is not changed.
        /// To set the size the svg is displayed at, use <see cref="SvgSize"/>.
        /// </summary>
        public int? Height { get; set; }
        /// <summary>
        /// The width and height of the svg image. If not set, the size of the drawing is used.
        /// </summary>
        public SvgSize SvgSize { get; } = new SvgSize();

        /// <summary>
        /// When true (the default), fonts that browsers usually don't have are replaced by common fonts,
        /// for example Aptos Narrow by Calibri and Aptos by Arial.
        /// The replacements are configured in <c>IEpplusFontConfiguration.WebFontSubstitutions</c>.
        /// Set to false if the page showing the svg provides the original fonts, for example as web fonts.
        /// Has no effect when <see cref="EmbedFonts"/> is true.
        /// </summary>
        public bool SubstituteWebFonts { get; set; } = true;

        /// <summary>
        /// When false (the default), fonts are referenced by name and the text is drawn with the fonts installed where the svg is viewed.
        /// <para>
        /// When true, the fonts are embedded in the svg, with only the characters used, so the svg looks the same everywhere.
        /// Only fonts with a license that allows embedding them on the web are embedded, such as fonts under the OFL or Apache license.
        /// Other fonts, such as Calibri, Aptos and Arial, are replaced by a compatible open font if one is installed (for example Carlito for Calibri),
        /// otherwise by the bundled Archivo Narrow font.
        /// To embed a font you hold a web font license for, return <c>Subset</c> for it from <c>IEpplusFontConfiguration.OnFontEmbedding</c>.
        /// </para>
        /// </summary>
        public bool EmbedFonts { get; set; } = false;

        /// <summary>
        /// When true (the default), a chart type that is not supported yet is rendered as the closest supported type,
        /// for example a 3D column chart as a 2D column chart.
        /// When false, a <see cref="System.NotSupportedException"/> is thrown for such charts.
        /// This property will be removed when all chart types are supported.
        /// </summary>
        public bool UseFallbackForUnsupportedChartTypes { get; set; } = true;

        /// <summary>
        /// When true (the default), the svg is enlarged to fit content that reaches outside the drawing,
        /// such as shadows, glow, borders and shapes like callouts, so nothing is cut off. Overflowing text is not included.
        /// When false, the svg has the size of the drawing and content outside it is clipped.
        /// </summary>
        public bool ExpandToContent { get; set; } = true;

        int _coordinateDecimals = 3;
        /// <summary>
        /// The number of decimals for coordinates and sizes in the svg. Default is 3.
        /// Fewer decimals give a smaller svg, especially for charts with many points. Allowed values are 0 to 15.
        /// </summary>
        /// <exception cref="System.ArgumentOutOfRangeException">If the value is less than 0 or greater than 15.</exception>
        public int CoordinateDecimals
        {
            get
            {
                return _coordinateDecimals;
            }
            set
            {
                if (value < 0 || value > 15)
                {
                    throw new System.ArgumentOutOfRangeException(nameof(CoordinateDecimals), "The number of decimals must be between 0 and 15.");
                }
                _coordinateDecimals = value;
            }
        }

        string _idPrefix = null;
        /// <summary>
        /// A prefix for the ids in the svg, so several svgs can be inlined in the same html page without id clashes.
        /// When null (the default), a unique prefix is created for each svg. Set a fixed prefix to get the same ids every time, for example in tests.
        /// An empty string writes the ids without a prefix.
        /// The prefix must start with a letter and may only contain letters, digits, '-' and '_'.
        /// </summary>
        /// <exception cref="System.ArgumentException">If the prefix contains invalid characters.</exception>
        public string IdPrefix
        {
            get
            {
                return _idPrefix;
            }
            set
            {
                if (string.IsNullOrEmpty(value) == false && IsValidIdPrefix(value) == false)
                {
                    throw new System.ArgumentException("The id prefix must start with a letter and may only contain letters, digits, '-' and '_'.", nameof(IdPrefix));
                }
                _idPrefix = value;
            }
        }

        private static bool IsValidIdPrefix(string prefix)
        {
            if (char.IsLetter(prefix[0]) == false) return false;
            foreach (var c in prefix)
            {
                if (char.IsLetterOrDigit(c) == false && c != '-' && c != '_') return false;
            }
            return true;
        }
    }
    
}