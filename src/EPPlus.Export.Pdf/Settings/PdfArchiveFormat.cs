namespace EPPlus.Export.Pdf.Settings
{
    internal enum PdfArchiveFormat
    {
        None,
        PdfA2a,
        PdfA3a,
        PdfA2b,
        PdfA3b,
        PdfA2u,
        PdfA3u,
    }

    internal static class PdfArchiveFormatExtensions
    {
        internal static bool IsPdfA(this PdfArchiveFormat f) => f != PdfArchiveFormat.None;
        internal static bool IsLevelA(this PdfArchiveFormat f) => f == PdfArchiveFormat.PdfA2a || f == PdfArchiveFormat.PdfA3a;
    }
}