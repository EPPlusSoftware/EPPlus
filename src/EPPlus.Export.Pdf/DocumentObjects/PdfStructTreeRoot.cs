using EPPlus.Export.Pdf.Helpers;
using System.Text;

namespace EPPlus.Export.Pdf.DocumentObjects
{
    internal class PdfStructTreeRoot : PdfObject
    {
        internal int RootElemObjectNumber;
        internal int ParentTreeObjectNumber;
        internal int ParentTreeNextKey;

        public PdfStructTreeRoot(int objectNumber, int version = 0) : base(objectNumber, version) { }

        protected override void WriteBody(PdfWriter w)
        {
            var sb = new StringBuilder();
            sb.Append("<< /Type /StructTreeRoot");
            sb.Append($"\n   /K {RootElemObjectNumber.ToPdfStringF0()} 0 R");
            sb.Append($"\n   /ParentTree {ParentTreeObjectNumber.ToPdfStringF0()} 0 R");
            sb.Append($"\n   /ParentTreeNextKey {ParentTreeNextKey.ToPdfStringF0()}");
            sb.Append("\n   /RoleMap << >> >>");
            w.Text(sb.ToString());
        }
    }
}