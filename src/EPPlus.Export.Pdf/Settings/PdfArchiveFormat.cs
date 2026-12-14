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