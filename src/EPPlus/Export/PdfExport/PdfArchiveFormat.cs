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
    /// The archival PDF format to target when exporting to PDF. Archival formats such as PDF/A
    /// (ISO 19005) are intended for long-term preservation. The file is self-contained. Fonts
    /// are embedded and device colours are pinned to an output intent. Features that could
    /// make faithful future reproduction uncertain are omitted.
    /// </summary>
    public enum PdfArchiveFormat
    {
        /// <summary>
        /// No archival format; a regular PDF 1.7 file is produced. This is the default.
        /// </summary>
        None,

        /// <summary>
        /// PDF/A-2, conformance level A ("accessible"). Level U plus a complete logical structure
        /// tree (Tagged PDF), so reading order and content semantics are exposed to assistive
        /// technology. Based on ISO 32000-1 (PDF 1.7).
        /// </summary>
        PdfA2a,

        /// <summary>
        /// PDF/A-3, conformance level A. Identical to <see cref="PdfA2a"/> except that PDF/A-3
        /// additionally permits embedding arbitrary file attachments. EPPlus does not embed any
        /// file attachments. Based on ISO 32000-1 (PDF 1.7).
        /// </summary>
        PdfA3a,

        /// <summary>
        /// PDF/A-2, conformance level B ("basic" - reliable visual reproduction).
        /// Based on ISO 32000-1 (PDF 1.7).
        /// </summary>
        PdfA2b,

        ///<summary>
        ///PDF/A-3, conformance level B. Identical requirements to <see cref="PdfA2b"/> except that
        /// PDF/A-3 additionally permits embedding arbitrary file attachments of any format. EPPlues does not embedd any file attachments.
        /// Based on ISO 32000-1 (PDF 1.7).
        /// </summary>
        PdfA3b,

        /// <summary>
        /// PDF/A-2, conformance level U. Level B plus the requirement that all text has Unicode
        /// mappings (via the fonts' ToUnicode CMaps). Based on ISO 32000-1 (PDF 1.7).
        /// </summary>
        PdfA2u,

        /// <summary>
        /// PDF/A-3, conformance level U. Identical to <see cref="PdfA2u"/> except that PDF/A-3
        /// additionally permits embedding arbitrary file attachments. Based on ISO 32000-1 (PDF 1.7).
        /// </summary>
        PdfA3u,
    }
}
