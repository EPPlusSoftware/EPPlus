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
        /// The width of the drawing in pixels used for calculating output image. Overrides the width of the drawing if set. If not set, the width will be calculated based on the drawing.
        /// For output sizing, use the <see cref="SvgSize"/> property instead.
        /// </summary>
        public int? Width { get; set; }
        /// <summary>
        /// The height of the drawing in pixels. Overrides the height of the drawing if set. If not set, the width will be calculated based on the drawing.
        /// For output sizing, use the <see cref="SvgSize"/> property instead.
        /// </summary>
        public int? Height { get; set; }
        /// <summary>
        /// Sets the width and height of the svg image. If not set, the size will be calculated based on the drawings dimensions.
        /// </summary>
        public SvgSize SvgSize { get; } = new SvgSize();

        /// <summary>
        /// The render target used for text layout. Only has an effect when <see cref="EmbedFonts"/> is
        /// false. <see cref="FontRenderTarget.Web"/> (the default) then substitutes fonts unlikely to be
        /// available to a browser, both when measuring and in the output, e.g. Aptos Narrow with Calibri.
        /// <see cref="FontRenderTarget.Document"/> keeps the requested fonts, for when they are made
        /// available to the consumer by other means.
        /// </summary>
        public FontRenderTarget FontTarget { get; set; } = FontRenderTarget.Web;

        /// <summary>
        /// When true (the default), text is measured with the requested fonts (no web font
        /// substitution) and the fonts are embedded in the svg as subsets that only hold the glyphs
        /// used, so the output does not depend on the fonts the browser has. A font is only embedded
        /// when its licence allows it, see <c>IEpplusFontConfiguration.OnFontEmbedding</c>; other fonts
        /// are referenced by name. When false, no font is embedded and <see cref="FontTarget"/>
        /// decides whether fonts are substituted.
        /// </summary>
        public bool EmbedFonts { get; set; } = true;

        /// <summary>
        /// When true (the default), a chart type that cannot be rendered yet is rendered as the closest supported chart type,
        /// for example a 3D column chart as a 2D column chart. The data, labels and formatting are kept, effects such as the 3D perspective are not.
        /// When false, rendering such a chart throws a <see cref="System.NotSupportedException"/>.
        /// This property will be removed when all chart types are supported.
        /// </summary>
        public bool UseFallbackForUnsupportedChartTypes { get; set; } = true;

        /// <summary>
        /// When true (the default), the svg is made larger than the drawing where its content reaches outside it, so nothing is cut off.
        /// This is the outer shadow and glow of a shape or the chart area, the half of the border that is outside the edge,
        /// and the geometry of shapes that reach outside their frame, such as the heart or the callouts with a line.
        /// The drawing keeps its coordinates, so the viewBox starts at a negative position when the content reaches outside the left or top edge.
        /// Text that overflows a shape is not included.
        /// When false, the svg has the size of the drawing and anything outside it is clipped.
        /// </summary>
        public bool ExpandToContent { get; set; } = true;

        int _coordinateDecimals = 3;
        /// <summary>
        /// The number of decimals for coordinates, sizes and other numbers in the svg. Default is 3, which is far below what is visible at any normal zoom.
        /// Fewer decimals give a smaller svg, especially for charts with many points. Trailing zeros are not written.
        /// Allowed values are 0 to 15.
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
        /// A prefix added to the ids in the svg (clip paths, gradients, patterns, filters and shared elements),
        /// so several svgs can be inlined in the same html page without their ids clashing.
        /// When null (the default), a unique prefix is created for each svg.
        /// Set a prefix to get the same ids every time, for example when comparing output in tests. An empty string writes the ids without a prefix.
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