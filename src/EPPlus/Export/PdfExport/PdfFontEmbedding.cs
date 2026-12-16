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
namespace OfficeOpenXml.Export.PdfExport
{
    /// <summary>
    /// Controls whether the fonts used in the document are embedded into the PDF.
    /// Ignored when <see cref="PdfExportSettings.ArchiveFormat"/> is not
    /// <see cref="PdfArchiveFormat.None"/>: archival formats (PDF/A) always embed every font.
    /// </summary>
    public enum PdfFontEmbedding
    {
        /// <summary>Every font is embedded (subsetted). Self-contained and portable. This is the default.</summary>
        EmbedAll,
        /// <summary>
        /// A font is embedded only when it has to be. Fonts whose used glyphs can all be
        /// represented by a standard single-byte encoding are referenced but not embedded
        /// (smaller file, relies on viewer substitution); everything else is embedded so no
        /// text is lost.
        /// </summary>
        EmbedWhenRequired,
        /// <summary>
        /// No font is embedded. Smallest file, but any glyph that cannot be represented by the
        /// standard encoding renders as the viewer's .notdef glyph. Not valid for PDF/A.
        /// </summary>
        NeverEmbed
    }
}