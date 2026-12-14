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
using EPPlus.Export.Pdf.Settings;
using System;

namespace EPPlus.Export.Pdf.DocumentObjects
{
    internal sealed class PdfDocumentInfo
    {
        internal string Title;
        internal string Author;
        internal string Subject;
        internal string Keywords;
        internal string Creator;
        internal string Producer;
        internal string Trapped;
        internal DateTimeOffset Date;

        internal static PdfDocumentInfo From(PdfDocumentSettings s)
        {
            return new PdfDocumentInfo
            {
                Title = s.Title ?? string.Empty,
                Author = s.Author ?? string.Empty,
                Subject = "EPPlus PDF Export with " + s.LicenseType + " for " + s.LicenseHolder,
                Keywords = "EPPlus, EPPlus Software, PDF, Export, " + s.LicenseType + ", " + s.LicenseHolder,
                Creator = "EPPlus Software " + s.LicenseType + ", " + s.LicenseHolder,
                Producer = "EPPlus Software PDF Exporter",
                Trapped = "False",
                Date = new DateTimeOffset(s.ExportTime == default(DateTime) ? DateTime.Now : s.ExportTime),
            };
        }
    }
}
