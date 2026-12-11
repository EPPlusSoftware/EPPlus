/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  10/07/2025         EPPlus Software AB           EPPlus.Fonts.OpenType 1.0
 *************************************************************************************************/
using EPPlus.Export.Pdf.Helpers;

namespace EPPlus.Export.Pdf.DocumentObjects
{
    internal class PdfCatalog : PdfObject
    {
        private readonly int pagesObjectNumber;
        internal int NamesObjectNumber = 0;
        internal int OutlinesObjectNumber = 0;
        internal int AcroFormObjectNumber = 0;
        internal int MetadataObjectNumber = 0;
        internal int OutputIntentObjectNumber = 0;
        internal int StructTreeRootObjectNumber = 0;
        internal string Lang = null;

        public PdfCatalog(int objectNumber, int pagesObjectNumber, int version = 0)
            : base(objectNumber, version)
        {
            this.pagesObjectNumber = pagesObjectNumber;
        }

        private string Body()
        {
            var sb = new System.Text.StringBuilder();
            sb.Append("<< /Type /Catalog\n");
            sb.Append($"   /Pages {pagesObjectNumber.ToPdfStringF0()} 0 R");
            if (MetadataObjectNumber > 0)
            {
                sb.Append($"\n   /Metadata {MetadataObjectNumber.ToPdfStringF0()} 0 R");
            }
            if (OutputIntentObjectNumber > 0)
            {
                sb.Append($"\n   /OutputIntents [ {OutputIntentObjectNumber.ToPdfStringF0()} 0 R ]");
            }
            if (StructTreeRootObjectNumber > 0)
            {
                sb.Append($"\n   /StructTreeRoot {StructTreeRootObjectNumber.ToPdfStringF0()} 0 R");
                sb.Append("\n   /MarkInfo << /Marked true >>");
            }
            if (!string.IsNullOrEmpty(Lang))
            {
                sb.Append($"\n   /Lang ({Lang})");
            }
            if (AcroFormObjectNumber > 0)
            {
                sb.Append($"\n   /AcroForm {AcroFormObjectNumber.ToPdfStringF0()} 0 R");
            }
            if (NamesObjectNumber > 0)
            {
                sb.Append($"\n   /Names {NamesObjectNumber.ToPdfStringF0()} 0 R");
            }
            if (OutlinesObjectNumber > 0)
            {
                sb.Append($"\n   /Outlines {OutlinesObjectNumber.ToPdfStringF0()} 0 R");
                sb.Append("\n   /PageMode /UseOutlines");
            }
            sb.Append(" >>");
            return sb.ToString();
        }

        protected override void WriteBody(PdfWriter w) => w.Text(Body());
    }
}
