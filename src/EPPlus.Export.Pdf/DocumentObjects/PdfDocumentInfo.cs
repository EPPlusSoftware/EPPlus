using EPPlus.Export.Pdf.Settings;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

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
