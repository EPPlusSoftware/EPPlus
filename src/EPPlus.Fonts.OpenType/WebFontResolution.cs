/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/16/2026         EPPlus Software AB           Font resolution per output kind
 *************************************************************************************************/
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Interfaces.Fonts;

namespace EPPlus.Fonts.OpenType
{
    /// <summary>
    /// The result of resolving a requested font for web output, see
    /// <see cref="OpenTypeFontEngine.ResolveWebFont"/>. Measurement and the web font planner use the
    /// same result, so the font that is embedded or referenced is the font that was measured.
    /// </summary>
    internal sealed class WebFontResolution
    {
        internal WebFontResolution(OpenTypeFont font, ITextShaper metricsShaper)
        {
            Font = font;
            MetricsShaper = metricsShaper;
        }

        /// <summary>
        /// The font the text is drawn with in the measurement: the requested font, a font of its
        /// fallback chain or the bundled Archivo Narrow. When <see cref="UseMetrics"/> is true it is
        /// only used to route code points to glyph fallbacks. Null only with a custom resolver that
        /// returns no font.
        /// </summary>
        internal OpenTypeFont Font { get; private set; }

        /// <summary>
        /// The shaper over the serialized metrics of the requested family, or null when the text is
        /// measured with <see cref="Font"/>.
        /// </summary>
        internal ITextShaper MetricsShaper { get; private set; }

        /// <summary>
        /// True when the text is measured with the serialized metrics of the requested family.
        /// </summary>
        internal bool UseMetrics
        {
            get { return MetricsShaper != null; }
        }
    }
}
