using EPPlus.Export.Pdf.Helpers;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace EPPlus.Export.Pdf.DocumentObjects
{
    internal class PdfStructParentTree : PdfObject
    {
        internal readonly List<KeyValuePair<int, List<int>>> Entries = new List<KeyValuePair<int, List<int>>>();

        public PdfStructParentTree(int objectNumber, int version = 0) : base(objectNumber, version) { }

        protected override void WriteBody(PdfWriter w)
        {
            var sb = new StringBuilder();
            sb.Append("<< /Nums [");
            foreach (var e in Entries)
                sb.Append($" {e.Key.ToPdfStringF0()} [ {string.Join(" ", e.Value.Select(n => n.ToPdfStringF0() + " 0 R"))} ]");
            sb.Append(" ] >>");
            w.Text(sb.ToString());
        }
    }
}