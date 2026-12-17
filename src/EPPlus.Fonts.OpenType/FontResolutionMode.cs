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

namespace EPPlus.Fonts.OpenType
{
    /// <summary>
    /// How a requested font is resolved to the font text is measured with. The output decides it:
    /// a document embeds whatever font it is measured with, web output either references fonts by
    /// name or embeds them, and each has its own requirements on the font.
    /// </summary>
    public enum FontResolutionMode
    {
        /// <summary>
        /// The requested font, then its fallback chain, then the serialized font metrics of the
        /// requested family, then the bundled Archivo Narrow. Used for documents such as PDF.
        /// </summary>
        Default = 0,

        /// <summary>
        /// Web output that references fonts by name. The requested font, then the fonts of its
        /// fallback chain that are metric-compatible with it, then its serialized font metrics,
        /// then the other fonts of its chain, then the bundled Archivo Narrow. A font of the chain
        /// that only looks similar never takes the place of the metrics, since the text is drawn
        /// with the requested font wherever the viewer has it.
        /// </summary>
        WebByName = 1,

        /// <summary>
        /// Web output that embeds the fonts it is measured with. The first font of the requested
        /// font and its fallback chain that is installed and may be embedded in web output
        /// (fsType, the name table licence and the OnFontEmbedding callback), otherwise the bundled
        /// Archivo Narrow. Serialized font metrics are never used. Script fallbacks prefer fonts that
        /// may be embedded; an installed script font that may not be embedded is only used when none
        /// of them has the glyph, and is then referenced by name.
        /// </summary>
        WebEmbedded = 2
    }
}
