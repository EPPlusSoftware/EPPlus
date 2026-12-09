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
using EPPlus.Export.Pdf.Enums;
using EPPlus.Export.Pdf.Resources;
using EPPlus.Export.Pdf.Settings;
using EPPlus.Fonts.OpenType.Integration;
using EPPlus.Graphics;
using OfficeOpenXml.Interfaces.Fonts;
using System.Collections.Generic;
using System.Diagnostics;
using Vector2 = EPPlus.Graphics.Geometry.Vector2;

namespace EPPlus.Export.Pdf.Layout
{
    [DebuggerDisplay("Content: {Name}")]
    internal class PdfCellContentLayout : Transform
    {
        internal const double CellHorizontalInset = 1.8d;  //I guessed this number

        public PdfCellAlignmentData CellAlignmentData;
        public bool Clip;
        public Rect Clipping;
        public bool IsHeaderFooter;
        public bool IsAddedContent;
        public bool IsHeading;
        public bool IsPrintTitle;
        public TextLayoutEngine textLayoutEngine;
        public TextLineCollection TextLines;
        public double LeftTextSpillLength = 0d;
        public double RightTextSpillLength = 0d;
        public double ScaleAnchorX;
        public double ScaleAnchorY;
        private double bottomMargin = 3.5d; //Guessed number
        private double rightMargin = CellHorizontalInset;

        public List<PdfShapedText> ShapedTexts { get; set; }

        public PdfCellContentLayout(PdfRenderSettings pageSettings, PdfDictionaries dictionaries, PdfCellBase cell, double x, double y, double width, double height, double scaleX = 1, double scaleY = 1, double rotation = 0, Transform parent = null)
            : base(x, y-height, width, height, scaleX, scaleY, rotation, parent)
        {
            Z = 2;
            CellAlignmentData = cell.ContentAligmnet;
            TextLines = cell.TextLines;
            ShapedTexts = cell.ShapedTexts;
            textLayoutEngine = cell.TextLayoutEngine;
            double totalTextHeight = 0d;
            foreach (var line in TextLines)
            {
                totalTextHeight += line.LargestAscent + line.LargestDescent;
            }
            double firstLineAscent = TextLines[0].LargestAscent;
            double lastLineAscent = TextLines[TextLines.Count - 1].LargestAscent;
            LocalPosition = PdfCellAlignment.CalculateAlignment(CellAlignmentData, cell.Text, TextLines.LineFragments[0].Width, totalTextHeight, firstLineAscent, lastLineAscent, LocalPosition.X, LocalPosition.Y, width, height, rightMargin, bottomMargin);
        }

        public PdfCellContentLayout(PdfRenderSettings pageSettings, PdfDictionaries dictionaries, PdfHeaderFooter headerFooter, double x, double y, double width, double height, double scaleX = 1, double scaleY = 1, double rotation = 0, Transform parent = null)
            : base(x, y, width, height, scaleX, scaleY, rotation, parent)
        {
            Z = 2;
            TextLines = headerFooter.Content.TextLines;
            ShapedTexts = headerFooter.Content.ShapedTexts;
            textLayoutEngine = headerFooter.Content.TextLayoutEngine;
            CellAlignmentData = headerFooter.Content.ContentAligmnet;
            double totalTextHeight = 0d;
            foreach (var line in TextLines)
            {
                totalTextHeight += line.LargestAscent + line.LargestDescent;
            }
            var newX = PdfCellAlignment.CalculateHorizontalAlignment(CellAlignmentData, TextLines.LineFragments[0].OriginalTextFragment.Text, TextLines[0].Width, LocalPosition.X, width, 0);
            LocalPosition = new Vector2 (newX, LocalPosition.Y);
        }

        internal void SetupClipping(double cellX, double cellY, double cellWidth, double cellHeight, bool spillLeft = false, bool spillRight = false)
        {
            double li = spillLeft ? 0d : rightMargin;
            double ri = spillRight ? 0d : rightMargin;
            Clip = true;
            Clipping = new Rect()
            {
                X = cellX + li,
                Y = cellY - cellHeight,
                Width = cellWidth - li - ri,
                Height = cellHeight
            };
        }

        internal void GidsAndCharMap(PdfDictionaries dictionaries)
        {
            foreach (var tf in ShapedTexts)
            {
                var usedFonts = tf.UsedFonts;
                var originalText = tf.ShapedText.OriginalText;
                foreach (var glyph in tf.ShapedText.Glyphs)
                {
                    if (glyph.FontId >= usedFonts.Count) continue;
                    var font = usedFonts[glyph.FontId];
                    var key = new FontKey(font.GetEnglishFontFamilyName(), font.NameTable.GetSubfamilyEnum());
                    var resource = dictionaries.Fonts[key];
                    resource.Gids.Add(glyph.GlyphId);
                    resource.fontData = font;
                    if (!resource.charactermappings.TryGetValue(glyph.GlyphId, out var existing) || existing == "\uFFFD")
                    {
                        resource.charactermappings[glyph.GlyphId] = ExtractCharactersForGlyph(glyph, originalText);
                    }
                }
            }
        }
        private string ExtractCharactersForGlyph(ShapedGlyph glyph, string textLine)
        {
            int start = glyph.ClusterIndex;

            // A glyph that consumes characters maps to exactly those characters. CharCount counts
            // UTF-16 code units, so surrogate pairs are preserved and a ligature (CharCount >= 2)
            // comes out as the whole cluster.
            if (glyph.CharCount > 0 && start < textLine.Length)
            {
                int count = glyph.CharCount;
                if (start + count > textLine.Length)
                    count = textLine.Length - start;
                return textLine.Substring(start, count);
            }

            // Continuation glyph (CharCount 0, from a one-to-many GSUB Multiple Substitution): it
            // shares its cluster's source position, so map it to that cluster's base code point.
            if (start < textLine.Length)
            {
                char c = textLine[start];
                if (char.IsHighSurrogate(c) && start + 1 < textLine.Length && char.IsLowSurrogate(textLine[start + 1]))
                    return textLine.Substring(start, 2);
                if (!char.IsSurrogate(c))
                    return c.ToString();
            }
            // No usable source character (cluster index out of range, or a lone surrogate):
            // U+FFFD keeps the glyph mapped - and PDF/A level U satisfied - without claiming a
            // specific character.
            return "\uFFFD";
        }
    }
}
