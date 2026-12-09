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
  12/09/2026         EPPlus Software AB           /FontFile3 for OpenType font programs with CFF outlines
 *************************************************************************************************/
using EPPlus.Export.Pdf.Helpers;
using EPPlus.Graphics;
using System;
using System.Text;

namespace EPPlus.Export.Pdf.DocumentObjects.Fonts
{
    /// <summary>
    /// Font descriptor flags
    /// </summary>
    [Flags]
    internal enum FontDescriptorFlags
    {
        FixedPitch = 1,
        Serif = 2,
        Symbolic = 4,
        Script = 8,
        NonSymbolic = 32,
        Italic = 64,
        AllCap = 65536,
        SmallCap = 131072,
        ForceBold = 262144,
    }

    internal class PdfFontDescriptor : PdfObject
    {
        private readonly string fontName;
        private readonly int flags;
        private readonly Rect fontBBox;
        private readonly double italicAngle;
        private readonly int ascent;
        private readonly int descent;
        private readonly double stemV;
        private readonly int capheight;
        private readonly int CidSetObjectNumber;
        private readonly int FontFileObjectNumber;
        private readonly bool FontFileIsOpenType;


        public PdfFontDescriptor(int objectNumber, string fontName, int flags, Rect fontBBox, double italicAngle, int ascent, int descent, double stemV, int capHeight, int fontFileObjectNumber = -1, int cidSetObjectNumber = -1, int version = 0, bool fontFileIsOpenType = false)
            : base(objectNumber, version)
        {
            this.fontName = fontName;
            this.flags = flags;
            this.fontBBox = fontBBox;
            this.italicAngle = italicAngle;
            this.ascent = ascent;
            this.descent = descent;
            this.stemV = stemV;
            capheight = capHeight;
            CidSetObjectNumber = cidSetObjectNumber;
            FontFileObjectNumber = fontFileObjectNumber;
            FontFileIsOpenType = fontFileIsOpenType;
        }

        private string Body()
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendFormat($"<<  /Type /FontDescriptor\n" +
                            $"    /FontName /{fontName.Replace(" ", "").ToPdfName()}\n" +
                            $"    /Flags {flags.ToPdfStringF0()}\n" +
                            $"    /FontBBox [{fontBBox.X.ToPdfStringF0()} {fontBBox.Y.ToPdfStringF0()} {fontBBox.Width.ToPdfStringF0()} {fontBBox.Height.ToPdfStringF0()}]\n" +
                            $"    /Ascent {ascent.ToPdfStringF0()}\n" +
                            $"    /Descent {descent.ToPdfStringF0()}\n" +
                            $"    /CapHeight {capheight.ToPdfStringF0()}\n" +
                            $"    /ItalicAngle {((int)italicAngle).ToPdfStringF0()}\n" +
                            $"    /StemV {((int)stemV).ToPdfStringF0()}");
            if (CidSetObjectNumber > 0)
            {
                sb.AppendFormat($"\n    /CIDSet {CidSetObjectNumber.ToPdfStringF0()} 0 R");
            }
            if (FontFileObjectNumber > 0)
            {
                // /FontFile2 may only hold a TrueType font program. An OpenType font program
                // (here one with CFF outlines) is a /FontFile3 stream with /Subtype /OpenType.
                var key = FontFileIsOpenType ? "FontFile3" : "FontFile2";
                sb.AppendFormat($"\n    /{key} {FontFileObjectNumber.ToPdfStringF0()} 0 R");
            }
            sb.AppendFormat(" >>");
            return sb.ToString();
        }

        protected override void WriteBody(PdfWriter w) => w.Text(Body());
    }
}
