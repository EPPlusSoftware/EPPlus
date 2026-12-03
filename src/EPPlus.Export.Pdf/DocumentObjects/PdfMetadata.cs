using EPPlus.Export.Pdf.Helpers;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EPPlus.Export.Pdf.DocumentObjects
{
    internal class PdfMetadata : PdfObject
    {
        private readonly PdfDocumentInfo _info;
        private readonly int _part;
        private readonly string _conformance;

        public PdfMetadata(int objectNumber, PdfDocumentInfo info, int part, string conformance, int version = 0)
            : base(objectNumber, version)
        {
            _info = info;
            _part = part;
            _conformance = conformance;
        }

        private string BuildXmp()
        {
            // Same instant as the Info /CreationDate and /ModDate, in ISO-8601 form.
            string date = _info.Date.ToString("yyyy-MM-ddTHH:mm:sszzz", CultureInfo.InvariantCulture);

            var sb = new StringBuilder(2048);
            sb.Append("<?xpacket begin=\"\uFEFF\" id=\"W5M0MpCehiHzreSzNTczkc9d\"?>\n");
            sb.Append("<x:xmpmeta xmlns:x=\"adobe:ns:meta/\">\n");
            sb.Append(" <rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\">\n");

            sb.Append("  <rdf:Description rdf:about=\"\" xmlns:pdfaid=\"http://www.aiim.org/pdfa/ns/id/\">\n");
            sb.Append("   <pdfaid:part>").Append(_part).Append("</pdfaid:part>\n");
            sb.Append("   <pdfaid:conformance>").Append(_conformance).Append("</pdfaid:conformance>\n");
            sb.Append("  </rdf:Description>\n");

            sb.Append("  <rdf:Description rdf:about=\"\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\">\n");
            sb.Append("   <dc:title><rdf:Alt><rdf:li xml:lang=\"x-default\">").Append(Xml(_info.Title)).Append("</rdf:li></rdf:Alt></dc:title>\n");
            sb.Append("   <dc:creator><rdf:Seq><rdf:li>").Append(Xml(_info.Author)).Append("</rdf:li></rdf:Seq></dc:creator>\n");
            sb.Append("   <dc:description><rdf:Alt><rdf:li xml:lang=\"x-default\">").Append(Xml(_info.Subject)).Append("</rdf:li></rdf:Alt></dc:description>\n");
            sb.Append("  </rdf:Description>\n");

            sb.Append("  <rdf:Description rdf:about=\"\" xmlns:xmp=\"http://ns.adobe.com/xap/1.0/\">\n");
            sb.Append("   <xmp:CreatorTool>").Append(Xml(_info.Creator)).Append("</xmp:CreatorTool>\n");
            sb.Append("   <xmp:CreateDate>").Append(date).Append("</xmp:CreateDate>\n");
            sb.Append("   <xmp:ModifyDate>").Append(date).Append("</xmp:ModifyDate>\n");
            sb.Append("  </rdf:Description>\n");

            sb.Append("  <rdf:Description rdf:about=\"\" xmlns:pdf=\"http://ns.adobe.com/pdf/1.3/\">\n");
            sb.Append("   <pdf:Producer>").Append(Xml(_info.Producer)).Append("</pdf:Producer>\n");
            sb.Append("   <pdf:Keywords>").Append(Xml(_info.Keywords)).Append("</pdf:Keywords>\n");
            sb.Append("   <pdf:Trapped>").Append(Xml(_info.Trapped)).Append("</pdf:Trapped>\n");
            sb.Append("  </rdf:Description>\n");

            sb.Append(" </rdf:RDF>\n");
            sb.Append("</x:xmpmeta>\n");

            // ~2 KB of packet padding so a downstream tool can edit metadata in place.
            for (int i = 0; i < 20; i++)
                sb.Append("                                                                                                    \n");
            sb.Append("<?xpacket end=\"w\"?>");
            return sb.ToString();
        }

        private static string Xml(string s)
        {
            if (string.IsNullOrEmpty(s)) return string.Empty;
            return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
                    .Replace("\"", "&quot;").Replace("'", "&apos;");
        }

        protected override void WriteBody(PdfWriter w)
        {
            // UTF-8, no filter: the <?xpacket begin="\uFEFF"?> encodes to the EF BB BF marker, and
            // high-byte text survives because we write raw bytes rather than via PdfWriter.Text (ASCII).
            var xmp = Encoding.UTF8.GetBytes(BuildXmp());
            w.Text($"<< /Type /Metadata /Subtype /XML /Length {xmp.Length.ToPdfStringF0()} >>\nstream\n");
            w.Bytes(xmp);
            w.Text("\nendstream");
        }
    }
}
