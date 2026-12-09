namespace OfficeOpenXml.Export.PdfExport
{
    /// <summary>
    /// The archival PDF format to target when exporting to PDF. Archival formats such as PDF/A
    /// (ISO 19005) are intended for long-term preservation: the file is self-contained — fonts
    /// are embedded and device colours are pinned to an output intent — and features that could
    /// make faithful future reproduction uncertain are omitted.
    /// </summary>
    public enum PdfArchiveFormat
    {
        /// <summary>No archival format; a regular PDF 1.7 file is produced. This is the default.</summary>
        None,

        PdfA2a,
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
