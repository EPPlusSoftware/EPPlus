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
  09/07/2026         EPPlus Software AB           Scale TJ kerning adjustments with units per em
  09/07/2026         EPPlus Software AB           Render glyph XOffset/YOffset (mark-to-base)
  12/09/2026         EPPlus Software AB           CIDs for fonts with CID-keyed CFF outlines
 *************************************************************************************************/
using EPPlus.Graphics;
using EPPlus.Graphics.Geometry;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using EPPlus.Fonts.OpenType.Integration;
using EPPlus.Export.Pdf.Layout;
using EPPlus.Export.Pdf.Helpers;
using EPPlus.Export.Pdf.Resources;
using EPPlus.Export.Pdf.Settings;
using EPPlus.Export.Pdf.Enums;
using static EPPlus.Export.Pdf.Resources.PdfFontResource;

namespace EPPlus.Export.Pdf.DocumentObjects
{
    internal class PdfContentStream : PdfObject
    {
        private readonly List<string> commands = new List<string>();
        private readonly Stack<(int index, string header)> _artifactMarks = new Stack<(int, string)>();

        public void BeginArtifact() => _artifactMarks.Push((commands.Count, "/Artifact BMC"));
        public void BeginArtifact(string type) => _artifactMarks.Push((commands.Count, $"/Artifact << /Type /{type.ToPdfName()} >> BDC"));

        public void EndArtifact()
        {
            if (_artifactMarks.Count == 0) return;
            var mark = _artifactMarks.Pop();
            if (commands.Count > mark.index)
            {
                commands.Insert(mark.index, mark.header);
                commands.Add("EMC");
            }
        }

        private readonly List<(int Mcid, string StructType)> _tagged = new List<(int, string)>();
        private readonly Stack<(int index, string structType, int mcid)> _tagMarks = new Stack<(int, string, int)>();
        private int _nextMcid;

        internal IReadOnlyList<(int Mcid, string StructType)> TaggedContent => _tagged;

        internal void BeginTag(string structType)
        {
            _tagMarks.Push((commands.Count, structType, _nextMcid));
        }

        internal void EndTag()
        {
            if (_tagMarks.Count == 0) return;
            var mark = _tagMarks.Pop();
            if (commands.Count > mark.index)
            {
                commands.Insert(mark.index, $"/{mark.structType} <</MCID {mark.mcid}>> BDC");
                commands.Add("EMC");
                _tagged.Add((mark.mcid, mark.structType));
                _nextMcid = mark.mcid + 1;
            }
        }

        public PdfContentStream(int objectNumber, string command = null, int version = 0)
            : base(objectNumber, version)
        {
            if (!string.IsNullOrEmpty(command))
            {
                commands.Add(command);
            }
        }

        public void AddCommand(string command)
        {
            commands.Add(command);
        }

        public void AddContentScale(double scale, double anchorX, double anchorY)
        {
            if (scale == 1d) return;
            double e = (1d - scale) * anchorX;
            double f = (1d - scale) * anchorY;
            commands.Add($"{scale.ToPdfString()} 0 0 {scale.ToPdfString()} {e.ToPdfString()} {f.ToPdfString()} cm");
        }

        public void AddCellLayout(PdfCellLayout cell, string label)
        {
            if (cell.Size.X <= 0d || cell.Size.Y <= 0d) return;
            BeginArtifact();
            if (cell.CellFillData.GradientFillData != null && cell.CellFillData.PatternStyle != ExcelFillStyle.Solid)
            {
                commands.Add("q");
                commands.Add("/Pattern cs");
                commands.Add($"/{label} scn");
                commands.Add($"{cell.LocalPosition.X.ToPdfString()} {cell.LocalPosition.Y.ToPdfString()} {cell.Size.X.ToPdfString()} {cell.Size.Y.ToPdfString()} re");
                commands.Add("f");
                commands.Add("Q");
            }
            else if (cell.CellFillData.BackgroundColor != Color.Empty && cell.CellFillData.PatternStyle == ExcelFillStyle.Solid)
            {
                commands.Add("q");
                commands.Add($"{GridLine.HalfWidth.ToPdfString()} w");
                commands.Add(cell.CellFillData.BackgroundColor.ToFillCommand());
                commands.Add(cell.CellFillData.enhanceGridLine ? Color.Black.ToStrokeCommand() : cell.CellFillData.BackgroundColor.ToStrokeCommand());
                commands.Add($"{cell.LocalPosition.X.ToPdfString()} {cell.LocalPosition.Y.ToPdfString()} {cell.Size.X.ToPdfString()} {cell.Size.Y.ToPdfString()} re");
                commands.Add("B");
                commands.Add("Q");
            }
            else if (cell.CellFillData.PatternStyle != ExcelFillStyle.None)
            {
                if (cell.CellFillData.BackgroundColor != Color.Empty)
                {
                    commands.Add("q");
                    commands.Add($"{GridLine.HalfWidth.ToPdfString()} w");
                    commands.Add(cell.CellFillData.BackgroundColor.ToFillCommand());
                    commands.Add(cell.CellFillData.BackgroundColor.ToStrokeCommand());
                    commands.Add($"{cell.LocalPosition.X.ToPdfString()} {cell.LocalPosition.Y.ToPdfString()} {cell.Size.X.ToPdfString()} {cell.Size.Y.ToPdfString()} re");
                    commands.Add("B");
                    commands.Add("Q");
                }
                commands.Add("q");
                commands.Add("/Pattern cs");
                commands.Add($"/{label} scn");
                commands.Add($"{cell.LocalPosition.X.ToPdfString()} {cell.LocalPosition.Y.ToPdfString()} {cell.Size.X.ToPdfString()} {cell.Size.Y.ToPdfString()} re");
                commands.Add("f");
                commands.Add("Q");
            }
            EndArtifact();
        }

        public void AddBorderLayout(PdfCellBorderLayout cell)
        {
            var borderRenderer = new PdfBorderRenderer(cell);
            if (borderRenderer.HasBorder())
            {
                BeginArtifact();
                commands.Add("q");
                borderRenderer.RenderBorder(this);
                commands.Add("Q");
                EndArtifact();
            }
        }

        public void AddText(PdfCellContentLayout cell, Vector2 position, double textRotation, PdfDictionaries dictionaries, PdfRenderSettings pageSettings)
        {
            double advanceY = 0d;
            double line0Width = cell.TextLines.Count > 0 ? cell.TextLines[0].Width : 0d;
            bool isVertical = cell.CellAlignmentData.IsVertical;
            double stackWidth = isVertical ? cell.TextLines.GetWidthOfCollection() : 0d;

            double rotation = textRotation * System.Math.PI / 180.0;
            for (int k = 0; k < cell.TextLines.Count; k++)
            {
                var line = cell.TextLines[k];
                double lineOffsetX = 0d;
                if (isVertical)
                {
                    lineOffsetX = (stackWidth - line.Width) / 2d;
                }
                else
                {
                    switch (cell.CellAlignmentData.HorizontalAlignment)
                    {
                        case ExcelHorizontalAlignment.Right:
                            lineOffsetX = line0Width - line.Width;
                            break;
                        case ExcelHorizontalAlignment.Center:
                        case ExcelHorizontalAlignment.CenterContinuous:
                        case ExcelHorizontalAlignment.Distributed:
                            lineOffsetX = (line0Width - line.Width) / 2d;
                            break;
                    }
                }
                double advanceX = 0;
                for (int i = 0; i < line.LineFragments.Count; i++)
                {
                    var textFormat = line.LineFragments[i];
                    // find which ShapedText owns this fragment
                    int shapedTextIndex = 0;
                    int shapedTextCharStart = 0;
                    for (int s = 0; s < cell.ShapedTexts.Count; s++)
                    {
                        int shapedTextCharCount = cell.ShapedTexts[s].ShapedText.Glyphs.Sum(g => g.CharCount);
                        if (textFormat.StartFullTextIdx < shapedTextCharStart + shapedTextCharCount)
                        {
                            shapedTextIndex = s;
                            break;
                        }
                        shapedTextCharStart += shapedTextCharCount;
                    }
                    var shapedText = cell.ShapedTexts[shapedTextIndex];

                    // find the starting glyph within that ShapedText using StartRtIdx
                    int glyphStart = 0;
                    int charOffsetInShapedText = textFormat.StartFullTextIdx - shapedTextCharStart;
                    int rtCharCount = 0;
                    for (int g = 0; g < shapedText.ShapedText.Glyphs.Length; g++)
                    {
                        if (rtCharCount >= charOffsetInShapedText)
                        {
                            glyphStart = g;
                            break;
                        }
                        rtCharCount += shapedText.ShapedText.Glyphs[g].CharCount;
                    }
                    var originalFragment = ((TextFragment)textFormat.OriginalTextFragment);
                    while (glyphStart < shapedText.ShapedText.Glyphs.Length && shapedText.ShapedText.Glyphs[glyphStart].GlyphId == 0)
                    {
                        shapedTextIndex++;
                        if (shapedTextIndex >= cell.ShapedTexts.Count)
                        {
                            break; // temp safety
                        }
                        shapedText = cell.ShapedTexts[shapedTextIndex];
                        glyphStart = 0;
                    }

                    var richInfo = originalFragment.RichTextOptions;
                    var textLength = shapedText.ShapedText.GetWidthInPoints((float)richInfo.Size);
                    var color = richInfo.FontColor;
                    var fontResource = dictionaries.GetFont(pageSettings, richInfo.Family, richInfo.SubFamily);
                    double size = richInfo.Size;
                    double scale = textFormat.OriginalTextFragment.RichTextOptions.Size / fontResource.fontData.HeadTable.UnitsPerEm;
                    Matrix3x3 textMatrix = new Matrix3x3(System.Math.Cos(rotation), System.Math.Sin(rotation), -System.Math.Sin(rotation), System.Math.Cos(rotation), position.X + lineOffsetX, position.Y + advanceY);
                    textMatrix = textMatrix * Matrix3x3.Translation(advanceX, 0);
                    if (richInfo.SuperScript)
                    {
                        var supOffX = fontResource.fontData.Os2Table.ySuperscriptXOffset * scale;
                        var supOffY = fontResource.fontData.Os2Table.ySuperscriptYOffset * scale;
                        var supSizeY = fontResource.fontData.Os2Table.ySuperscriptYSize * scale;
                        textMatrix = textMatrix * Matrix3x3.Translation(supOffX, supOffY);
                        size = supSizeY;
                    }
                    else if (richInfo.SubScript)
                    {
                        var supOffX = fontResource.fontData.Os2Table.ySubscriptXOffset * scale;
                        var supOffY = fontResource.fontData.Os2Table.ySubscriptYOffset * scale;
                        var supSizeY = fontResource.fontData.Os2Table.ySubscriptYSize * scale;
                        textMatrix = textMatrix * Matrix3x3.Translation(supOffX, supOffY);
                        size = supSizeY;
                    }
                    if (richInfo.UnderlineType != 12)
                    {
                        var underlinePos = fontResource.fontData.PostTable.underlinePosition * scale;
                        var underlineWidth = fontResource.fontData.PostTable.underlineThickness * scale;
                        var start = textMatrix.Transform(new Vector2(0, underlinePos));
                        var end = textMatrix.Transform(new Vector2(textLength, underlinePos));
                        commands.Add($"{underlineWidth.ToPdfString()} w");
                        commands.Add($"{start.X.ToPdfString()} {start.Y.ToPdfString()} m");
                        commands.Add($"{end.X.ToPdfString()} {end.Y.ToPdfString()} l");
                        commands.Add($"S");
                        if (richInfo.UnderlineType == 4)
                        {
                            var gap = underlineWidth * 2.0;
                            var start2 = textMatrix.Transform(new Vector2(0, underlinePos - gap));
                            var end2 = textMatrix.Transform(new Vector2(textLength, underlinePos - gap));
                            commands.Add($"{underlineWidth.ToPdfString()} w");
                            commands.Add($"{start2.X.ToPdfString()} {start2.Y.ToPdfString()} m");
                            commands.Add($"{end2.X.ToPdfString()} {end2.Y.ToPdfString()} l");
                            commands.Add($"S");
                        }
                    }
                    if (richInfo.StrikeType > 1)
                    {
                        var strikePos = fontResource.fontData.Os2Table.yStrikeoutPosition * scale;
                        var strikeWidth = fontResource.fontData.Os2Table.yStrikeoutSize * scale;
                        var start = textMatrix.Transform(new Vector2(0, strikePos));
                        var end = textMatrix.Transform(new Vector2(textLength, strikePos));
                        commands.Add($"{strikeWidth.ToPdfString()} w");
                        commands.Add($"{start.X.ToPdfString()} {start.Y.ToPdfString()} m");
                        commands.Add($"{end.X.ToPdfString()} {end.Y.ToPdfString()} l");
                        commands.Add($"S");
                    }
                    commands.Add("BT");
                    commands.Add((pageSettings.BlackAndWhite ? Color.Black : color).ToFillCommand());
                    commands.Add($"{textMatrix.A.ToPdfStringF4()} {textMatrix.B.ToPdfStringF4()} {textMatrix.C.ToPdfStringF4()} {textMatrix.D.ToPdfStringF4()} {textMatrix.E.ToPdfStringF4()} {textMatrix.F.ToPdfStringF4()} Tm");
                    byte currentFontId = shapedText.ShapedText.Glyphs.Length > 0 ? shapedText.ShapedText.Glyphs[0].FontId : (byte)0;
                    string currentFontLabel = shapedText.FontIdMap.ContainsKey(currentFontId)
                        ? shapedText.FontIdMap[currentFontId]
                        : fontResource.Label;
                    commands.Add($"/{currentFontLabel} {size.ToPdfString()} Tf");
                    int fragmentCharCount = textFormat.Text.Length;
                    int charsRendered = 0;
                    var sb = new StringBuilder();
                    sb.Append("[");

                    // Text rise currently in effect inside the TJ sequence below, in unscaled
                    // text space units. Text rise is part of the text state and is NOT reset by
                    // BT/ET, so it has to be put back to zero before leaving this block.
                    double currentRise = 0.0;

                    for (int j = glyphStart; j < shapedText.ShapedText.Glyphs.Length; j++)
                    {
                        var glyph = shapedText.ShapedText.Glyphs[j];

                        // Stop once this fragment's characters are all accounted for - but only
                        // at a glyph that actually consumes a character. A glyph with CharCount 0
                        // is a CONTINUATION of the preceding glyph's cluster (GSUB Multiple
                        // Substitution expands one character into several glyphs, and the whole
                        // CharCount sits on the first of them). Breaking on it would drop the
                        // tail of the cluster whenever the expansion falls at the end of a
                        // fragment - e.g. rendering only the first glyph of a decomposed
                        // character.
                        if (charsRendered >= fragmentCharCount && glyph.CharCount > 0)
                            break;

                        if (glyph.FontId != currentFontId)
                        {
                            // Close TJ array, switch font, open new TJ array
                            sb.Append("] TJ\n");
                            sb.Append($"/{shapedText.FontIdMap[glyph.FontId]} {size.ToPdfString()} Tf\n");
                            sb.Append("[");
                            currentFontId = glyph.FontId;
                        }

                        // Glyph metrics are in font units, TJ numbers are in 1/1000 em, so
                        // offsets and advances have to be scaled by 1000 / unitsPerEm. The em
                        // square is resolved per glyph because a fallback font can use a
                        // different one than the primary font. Same scaling as /W in PdfCIDFont.
                        ushort unitsPerEm = GetUnitsPerEm(
                            shapedText.ShapedText.FontUnitsPerEm,
                            glyph.FontId,
                            fontResource.fontData.HeadTable.UnitsPerEm);

                        // A vertical offset cannot be expressed inside a TJ array, which only
                        // adjusts horizontally. Ts (text rise) shifts the baseline without
                        // touching the text matrix, so the horizontal position accumulated by
                        // the preceding TJ advances is preserved. Ts is a text state operator
                        // and must sit outside the array, hence the close and reopen.
                        double rise = glyph.YOffset == 0 ? 0.0 : glyph.YOffset * size / unitsPerEm;
                        if (rise != currentRise)
                        {
                            sb.Append($"] TJ\n{rise.ToPdfStringF4()} Ts\n[");
                            currentRise = rise;
                        }

                        // A horizontal offset IS a pen displacement, so TJ can express it. It is
                        // applied before the glyph and taken back after it, leaving the pen where
                        // it would have been. Positive TJ numbers move left, hence the negation.
                        double xOffset = glyph.XOffset == 0 ? 0.0 : glyph.XOffset * 1000.0 / unitsPerEm;
                        if (xOffset != 0.0)
                        {
                            sb.Append($"{(-xOffset).ToPdfStringF0()} ");
                        }

                        // The code is the CID, which is the glyph ID except for a font with
                        // CID-keyed CFF outlines. Same font lookup as PdfCellContentLayout.GidsAndCharMap.
                        var usedFonts = shapedText.UsedFonts;
                        var glyphFont = usedFonts != null && glyph.FontId < usedFonts.Count ? usedFonts[glyph.FontId] : null;
                        var glyphRes = glyphFont != null
                            ? dictionaries.GetFont(pageSettings, glyphFont.GetEnglishFontFamilyName(), glyphFont.NameTable.GetSubfamilyEnum())
                            : fontResource;

                        if (glyphRes.EmbedMode == FontEmbedMode.SimpleNonEmbedded)
                        {
                            // Simple WinAnsi font: write the single byte of the glyph's source character.
                            if (glyphRes.charactermappings.TryGetValue(glyph.GlyphId, out var src)
                                && src.Length == 1 && WinAnsiEncoding.TryGetCode(src[0], out var code))
                            {
                                sb.Append($"<{code:X2}>");
                            }
                            else
                            {
                                // NeverEmbed on a glyph WinAnsi can't represent: emit an undefined code → viewer shows .notdef.
                                sb.Append("<7F>");
                            }
                        }
                        else
                        {
                            sb.Append($"<{PdfFontResource.GetCharacterCode(glyphFont, glyph.GlyphId):X4}>");
                        }

                        if (xOffset != 0.0)
                        {
                            sb.Append($" {xOffset.ToPdfStringF0()}");
                        }

                        int kerning = glyph.XAdvance - glyph.BaseAdvance;
                        if (kerning != 0)
                        {
                            double adjustment = -(kerning * 1000.0 / unitsPerEm);
                            sb.Append($" {adjustment.ToPdfStringF0()}");
                        }
                        if (j < shapedText.ShapedText.Glyphs.Length - 1)
                        {
                            sb.Append(" ");
                        }
                        charsRendered += glyph.CharCount;
                    }
                    advanceX += textLength;
                    commands.Add(sb.ToString() + "] TJ");
                    if (currentRise != 0.0)
                    {
                        commands.Add("0 Ts");
                    }
                    commands.Add("ET");
                }
                advanceY -= (line.LargestAscent + line.LargestDescent);
            }
        }

        /// <summary>
        /// Resolves the em square to use when converting font units to text space units for a
        /// single glyph. Fallback fonts are allowed to have a different units per em than the
        /// primary font, which is why the value is indexed by the font id of the glyph.
        /// </summary>
        /// <param name="fontUnitsPerEm">Units per em indexed by font id, from the shaping result.</param>
        /// <param name="fontId">The font id of the glyph being written.</param>
        /// <param name="defaultUnitsPerEm">Units per em of the primary font, used as a fallback.</param>
        private static ushort GetUnitsPerEm(ushort[] fontUnitsPerEm, byte fontId, ushort defaultUnitsPerEm)
        {
            if (fontUnitsPerEm != null && fontUnitsPerEm.Length > 0)
            {
                if (fontId < fontUnitsPerEm.Length && fontUnitsPerEm[fontId] > 0)
                {
                    return fontUnitsPerEm[fontId];
                }

                if (fontUnitsPerEm[0] > 0)
                {
                    return fontUnitsPerEm[0];
                }
            }

            return defaultUnitsPerEm > 0 ? defaultUnitsPerEm : (ushort)1000;
        }

        public void AddCellContentLayout(PdfCellContentLayout cell, PdfDictionaries dictionaries, PdfRenderSettings pageSettings)
        {
            bool levelA = pageSettings.ArchiveFormat.IsLevelA();
            bool artifact = levelA && (cell.IsHeaderFooter || cell.IsPrintTitle);
            bool tag = levelA && !artifact;

            if (artifact) BeginArtifact();
            else if (tag) BeginTag("P");

            commands.Add("q");
            if (cell.Clip) AddClipping(cell);
            AddText(cell, cell.LocalPosition, cell.CellAlignmentData.TextRotation, dictionaries, pageSettings);
            commands.Add("Q");

            if (artifact) EndArtifact();
            else if (tag) EndTag();
        }

        private void AddClipping(PdfCellContentLayout cell)
        {
            commands.Add($"{cell.Clipping.X.ToPdfString()} {cell.Clipping.Y.ToPdfString()} {cell.Clipping.Width.ToPdfString()} {cell.Clipping.Height.ToPdfString()} re W n");
        }

        public void AddInnerGridLines(Transform pageLayout)
        {
            if (pageLayout is not PdfPageLayout pl) return;
            if (pl.isCommentsPage) return;
            BeginArtifact();
            commands.Add("q");
            commands.Add($"{GridLine.Width.ToPdfString()} w");
            commands.Add(Color.Black.ToFillCommand());
            foreach (var line in pl.GridLines)
            {
                string w, h;
                if (line.X1 == line.X2)
                {
                    w = GridLine.Width.ToPdfStringF4();
                    h = System.Math.Abs(line.Y2 - line.Y1).ToPdfStringF4();
                }
                else
                {
                    w = System.Math.Abs(line.X2 - line.X1).ToPdfStringF4();
                    h = GridLine.Width.ToPdfStringF4();
                }
                var x = Math.Min(line.X1, line.X2);
                var y = Math.Min(line.Y1, line.Y2);
                commands.Add($"{x.ToPdfStringF4()} {y.ToPdfStringF4()} {w} {h} re");
            }
            commands.Add("f");
            commands.Add("Q");
            EndArtifact();
        }

        public void AddImage(string label, double x, double y, double width, double height)
        {
            BeginArtifact();
            commands.Add("q");
            commands.Add($"{width.ToPdfString()} 0 0 {height.ToPdfString()} {x.ToPdfString()} {y.ToPdfString()} cm");
            commands.Add($"/{label} Do");
            commands.Add("Q");
            EndArtifact();
        }
        public void AddPrintTitleGridLines(Transform pageLayout)
        {
            if (pageLayout is not PdfPageLayout pl) return;
            if (pl.isCommentsPage) return;
            BeginArtifact();
            commands.Add("q");
            commands.Add($"{GridLine.Width.ToPdfString()} w");
            commands.Add(Color.Black.ToFillCommand());
            foreach (var line in pl.PrintTitleGridLines)
            {
                string w, h;
                if (line.X1 == line.X2)
                {
                    w = GridLine.Width.ToPdfStringF4();
                    h = System.Math.Abs(line.Y2 - line.Y1).ToPdfStringF4();
                }
                else
                {
                    w = System.Math.Abs(line.X2 - line.X1).ToPdfStringF4();
                    h = GridLine.Width.ToPdfStringF4();
                }
                var x = Math.Min(line.X1, line.X2);
                var y = Math.Min(line.Y1, line.Y2);
                commands.Add($"{x.ToPdfStringF4()} {y.ToPdfStringF4()} {w} {h} re");
            }
            commands.Add("f");
            commands.Add("Q");
            EndArtifact();
        }

        public void AddOuterGridBorder(Transform pageLayout)
        {
            if (pageLayout is not PdfPageLayout pl) return;
            if (pl.isCommentsPage) return;
            BeginArtifact();
            commands.Add("q");
            commands.Add("1.0 w");
            commands.Add("2 J");
            commands.Add("[] 0 d");
            commands.Add(Color.Black.ToStrokeCommand());
            foreach (var line in pl.BorderLines)
            {
                commands.Add($"{line.X1.ToPdfStringF4()} {line.Y1.ToPdfStringF4()} m");
                commands.Add($"{line.X2.ToPdfStringF4()} {line.Y2.ToPdfStringF4()} l");
            }
            commands.Add("S");
            commands.Add("Q");
            EndArtifact();
        }

        public void AddMarginClipping(PdfPageLayout pageLayout, PdfRenderSettings pageSettings)
        {
            if (pageLayout is not PdfPageLayout pl) return;
            if (pageLayout.isCommentsPage) return;
            if (pl.BorderLines.Count == 0) return;
            double top = double.MinValue;
            double bottom = double.MaxValue;
            double left = double.MaxValue;
            double right = double.MinValue;
            foreach (var line in pl.BorderLines)
            {
                top = System.Math.Max(top, System.Math.Max(line.Y1, line.Y2));
                bottom = System.Math.Min(bottom, System.Math.Min(line.Y1, line.Y2));
                left = System.Math.Min(left, System.Math.Min(line.X1, line.X2));
                right = System.Math.Max(right, System.Math.Max(line.X1, line.X2));
            }
            //right = System.Math.Min(right, pageSettings.PageSize.WidthPu);
            //bottom = System.Math.Max(bottom, 0d);
            var pad = GridLine.Width * 4;
            var x = left + pl.HeadingWidth + pl.PrintTitleWidth - pad;
            var y = bottom - pad;
            var width = (right - left - pl.HeadingWidth - pl.PrintTitleWidth) + pad * 2;
            var height = (top - pl.HeadingHeight - pl.PrintTitleHeight - bottom) + pad * 2;
            commands.Add($"{x.ToPdfString()} {y.ToPdfString()} {width.ToPdfString()} {height.ToPdfString()} re W n");
        }

        public void AddDataBarLayout(PdfDataBarLayout bar)
        {
            if (bar.Size.X <= 0d || bar.Size.Y <= 0d) return;

            const double inset = 1.0;
            double leftX = bar.LocalPosition.X + inset;
            double barY = bar.LocalPosition.Y + inset;
            double innerW = bar.Size.X - 2 * inset;
            double barH = bar.Size.Y - 2 * inset;
            if (innerW <= 0d || barH <= 0d) return;

            double axisX = leftX + bar.AxisFraction * innerW;
            double frac = bar.Percentage / 100d;

            double barX, barW;
            if (bar.IsNegative)                                   // grow left from the axis
            {
                barW = frac * (bar.AxisFraction * innerW);
                barX = axisX - barW;
            }
            else                                                  // grow right from the axis (or left edge)
            {
                barW = frac * ((1d - bar.AxisFraction) * innerW);
                barX = axisX;
            }

            if (bar.IsRightToLeft)                                 // mirror within the inner area
                barX = leftX + innerW - (barX - leftX) - barW;

            if (barW > 0d && bar.FillColor != Color.Empty)
            {
                BeginArtifact();
                commands.Add("q");
                if (bar.Gradient)
                {
                    // Excel's data bar gradient is solid at the axis end and fades lighter toward the value
                    // end. Approximate with thin solid slices — cheap, no per-bar shading objects.
                    bool solidAtLeft = bar.IsNegative ? bar.IsRightToLeft : !bar.IsRightToLeft;
                    const int slices = 24;
                    double sliceW = barW / slices;
                    for (int i = 0; i < slices; i++)
                    {
                        double t = (i + 0.5) / slices;            // left -> right across the bar
                        double mix = solidAtLeft ? t : 1d - t;    // 0 at the solid (axis) end, 1 at the faded end
                        Color c = PdfColor.LerpToWhite(bar.FillColor, mix);
                        double sx = barX + i * sliceW;
                        commands.Add(c.ToFillCommand());
                        // +0.3 overlap so slice seams don't show as hairlines
                        commands.Add($"{sx.ToPdfString()} {barY.ToPdfString()} {(sliceW + 0.3).ToPdfString()} {barH.ToPdfString()} re");
                        commands.Add("f");
                    }
                }
                else
                {
                    commands.Add(bar.FillColor.ToFillCommand());
                    commands.Add($"{barX.ToPdfString()} {barY.ToPdfString()} {barW.ToPdfString()} {barH.ToPdfString()} re");
                    commands.Add("f");
                }

                // Border: stroke the whole bar outline once (not per slice).
                if (bar.BorderColor != null)
                {
                    commands.Add(bar.BorderColor.Value.ToStrokeCommand());
                    commands.Add($"{GridLine.HalfWidth.ToPdfString()} w");
                    commands.Add($"{barX.ToPdfString()} {barY.ToPdfString()} {barW.ToPdfString()} {barH.ToPdfString()} re");
                    commands.Add("S");
                }
                commands.Add("Q");
                EndArtifact();
            }

            if (bar.AxisColor != null)                            // thin vertical axis line
            {
                BeginArtifact();
                commands.Add("q");
                commands.Add(bar.AxisColor.Value.ToStrokeCommand());
                commands.Add($"{(GridLine.Width*3).ToPdfString()} w");   // thicker (was GridLine.HalfWidth)
                commands.Add("[1 1] 0 d");                            // dash: 2 pts on, 2 pts off
                commands.Add($"{axisX.ToPdfString()} {barY.ToPdfString()} m");
                commands.Add($"{axisX.ToPdfString()} {(barY + barH).ToPdfString()} l");
                commands.Add("S");
                commands.Add("Q");
                EndArtifact();
            }
        }

        public void AddIconLayout(PdfIconLayout icon)
        {
            double cellW = icon.Size.X, cellH = icon.Size.Y;
            if (cellW <= 0d || cellH <= 0d) return;

            const double inset = 1.5;
            double size = icon.IconSize > 0d ? icon.IconSize : System.Math.Min(cellW, cellH) - 2 * inset;

            double maxW = cellW - 2 * inset;
            double maxH = cellH - 2 * inset;
            if (maxW > 0d && size > maxW) size = maxW;   // never wider than the cell
            if (maxH > 0d && size > maxH) size = maxH;   // never taller than the cell
            if (size <= 0d) return;

            double iconX = icon.LocalPosition.X + inset;   // always left
            double iconY;
            switch (icon.VerticalAlignment)
            {
                case ExcelVerticalAlignment.Top:
                case ExcelVerticalAlignment.Distributed:
                case ExcelVerticalAlignment.Justify:
                    iconY = icon.LocalPosition.Y + (cellH - size) - inset;   // top of cell
                    break;
                case ExcelVerticalAlignment.Center:
                    iconY = icon.LocalPosition.Y + (cellH - size) / 2d;      // middle
                    break;
                case ExcelVerticalAlignment.Bottom:
                default:
                    iconY = icon.LocalPosition.Y + inset;                    // bottom of cell
                    break;
            }
            double s = size / 100d;
            BeginArtifact();
            commands.Add("q");
            commands.Add($"{s.ToPdfString()} 0 0 {s.ToPdfString()} {iconX.ToPdfString()} {iconY.ToPdfString()} cm");
            PdfIconRenderer.Render(icon.IconName, this);
            commands.Add("Q");
            EndArtifact();
        }

        protected override void WriteBody(PdfWriter w)
        {
            var content = string.Join("\n", commands.ToArray()) + "\n";
            if (w.IsDebug)
            {
                w.Text($"<< /Length {Encoding.ASCII.GetByteCount(content).ToPdfStringF0()} >>\nstream\n{content}endstream");
                return;
            }
            var body = PdfFlate.Compress(Encoding.ASCII.GetBytes(content), w.CompressionLevel);
            w.Text($"<< /Filter /FlateDecode /Length {body.Length.ToPdfStringF0()} >>\nstream\n");
            w.Bytes(body);
            w.Text("\nendstream");
        }

    }
}