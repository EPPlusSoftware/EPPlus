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
  12/09/2026         EPPlus Software AB           Fonts with CFF outlines as /FontFile3 /OpenType
 *************************************************************************************************/
using EPPlus.Export.Pdf.Helpers;
using EPPlus.Fonts.OpenType;

namespace EPPlus.Export.Pdf.DocumentObjects.Fonts
{
    internal class PdfFontStream : PdfObject
    {
        // A font with CFF outlines cannot be subset yet and is embedded whole, as an OpenType
        // font program (/FontFile3 /Subtype /OpenType). A viewer draws the glyphs from the CFF
        // table and takes the widths from /W, and the text is already shaped, so the layout
        // tables (GSUB, GPOS, GDEF, BASE, JSTF...) and other tables a viewer does not read are
        // left out. The required OpenType tables are kept, so the font program stays valid.
        private static readonly string[] CffEmbeddedTables =
        {
            "CFF ", "cmap", "head", "hhea", "hmtx", "maxp", "name", "OS/2", "post"
        };

        private readonly OpenTypeFont FontData;

        public PdfFontStream(int objectNumber, OpenTypeFont fontData, int version = 0) : base(objectNumber, version)
        {
            FontData = fontData;
        }

        protected override void WriteBody(PdfWriter w)
        {
            if (FontData.HasCffOutlines)
            {
                WriteOpenTypeCffBody(w);
            }
            else
            {
                WriteTrueTypeBody(w);
            }
        }

        private void WriteTrueTypeBody(PdfWriter w)
        {
            var raw = FontData.Serialize();
            var body = PdfFlate.Compress(raw, w.CompressionLevel);
            w.Text($"<< /Filter /FlateDecode /Length {body.Length.ToPdfStringF0()} /Length1 {raw.Length.ToPdfStringF0()} >>\nstream\n");
            w.Bytes(body);
            w.Text("\nendstream");
        }

        // /Length1 only applies to Type 1 and TrueType font programs and is not written here.
        private void WriteOpenTypeCffBody(PdfWriter w)
        {
            var raw = FontData.Serialize(CffEmbeddedTables);
            var body = PdfFlate.Compress(raw, w.CompressionLevel);
            w.Text($"<< /Subtype /OpenType /Filter /FlateDecode /Length {body.Length.ToPdfStringF0()} >>\nstream\n");
            w.Bytes(body);
            w.Text("\nendstream");
        }
    }
}
