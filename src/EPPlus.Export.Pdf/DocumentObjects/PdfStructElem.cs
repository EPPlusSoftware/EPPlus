using EPPlus.Export.Pdf.Helpers;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace EPPlus.Export.Pdf.DocumentObjects
{
    internal class PdfStructElem : PdfObject
    {
        internal string S;
        internal int ParentObjectNumber;
        internal int PageObjectNumber;
        internal int Mcid = -1;
        internal List<int> Kids;

        public PdfStructElem(int objectNumber, string s, int parentObjectNumber, int version = 0)
            : base(objectNumber, version)
        {
            S = s;
            ParentObjectNumber = parentObjectNumber;
        }

        protected override void WriteBody(PdfWriter w)
        {
            var sb = new StringBuilder();
            sb.Append($"<< /Type /StructElem /S /{S}");
            sb.Append($" /P {ParentObjectNumber.ToPdfStringF0()} 0 R");
            if (PageObjectNumber > 0)
                sb.Append($" /Pg {PageObjectNumber.ToPdfStringF0()} 0 R");
            if (Kids != null && Kids.Count > 0)
                sb.Append($" /K [ {string.Join(" ", Kids.Select(k => k.ToPdfStringF0() + " 0 R"))} ]");
            else if (Mcid >= 0)
                sb.Append($" /K {Mcid.ToPdfStringF0()}");
            sb.Append(" >>");
            w.Text(sb.ToString());
        }
    }
}