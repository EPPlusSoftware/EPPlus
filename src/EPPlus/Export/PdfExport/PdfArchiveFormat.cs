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
        /// <summary>
        /// PDF/A-2, conformance level B ("basic" - reliable visual reproduction).
        /// Based on ISO 32000-1 (PDF 1.7).
        /// </summary>
        PdfA2b
    }
}
