/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  01/15/2025         EPPlus Software AB           Initial implementation
  01/19/2026         EPPlus Software AB           Added Single Adjustment support (GPOS Type 1)
  02/05/2026         EPPlus Software AB           Added IFontProvider support for fallback fonts
  03/20/2026         EPPlus Software AB           ResetFontTracking made private, called automatically
  12/07/2026         EPPlus Software AB           GSUB per font run, keeping mixed-font text in order
  12/09/2026         EPPlus Software AB           Emoji sequence parts follow the font of their base glyph
  12/11/2026         EPPlus Software AB           Glyph resolution shared with vertical mapping
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.TextShaping.Kerning;
using EPPlus.Fonts.OpenType.TextShaping.Positioning;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Interfaces.Fonts;
using OfficeOpenXml.Interfaces.RichText;
using System;
using System.Collections.Generic;

namespace EPPlus.Fonts.OpenType.TextShaping
{
    public partial class TextShaper : ITextShaper
    {
        private readonly OpenTypeFont _primaryFont;
        private readonly KerningProvider _kerningProvider;
        private readonly MarkToBaseProvider _markToBaseProvider;
        private readonly SingleAdjustmentProvider _singleAdjustmentProvider;
        private readonly GsubPipeline _primaryGsub;
        private readonly IFontProvider _fontProvider;

        // The provider's emoji font, for the parts of an emoji sequence that are not emoji on
        // their own (U+20E3). Null when the provider has no emoji font to offer.
        private readonly IEmojiFontProvider _emojiFontProvider;

        // GSUB pipelines for fallback fonts, created the first time a font contributes a run of
        // glyphs. The shaper is not thread-safe (OpenTypeFonts.GetTextShaper hands out one per
        // thread), so no locking is needed.
        private readonly Dictionary<OpenTypeFont, GsubPipeline> _fallbackGsub = new Dictionary<OpenTypeFont, GsubPipeline>();

        // Font tracking for multi-font support
        private readonly Dictionary<OpenTypeFont, byte> _fontToIdMap = new Dictionary<OpenTypeFont, byte>();
        private readonly List<OpenTypeFont> _usedFonts = new List<OpenTypeFont>();

        private const ushort DEFAULT_UNITS_PER_EM = 1000;

        public ushort UnitsPerEm
        {
            get
            {
                if (_primaryFont?.HeadTable?.UnitsPerEm == null || _primaryFont.HeadTable.UnitsPerEm == 0)
                {
                    return DEFAULT_UNITS_PER_EM;
                }
                return _primaryFont.HeadTable.UnitsPerEm;
            }
        }

        /// <inheritdoc/>
        public bool HasGlyphIds
        {
            get { return true; }
        }

        /// <summary>
        /// Creates a TextShaper with automatic emoji fallback (DefaultFontProvider).
        /// NOTE: In most cases, prefer OpenTypeFonts.GetTextShaper() over creating
        /// instances directly. It provides a thread-local cached instance and avoids
        /// duplicate caches across the codebase.
        /// </summary>
        public TextShaper(OpenTypeFontEngine engine, OpenTypeFont font)
            : this(new DefaultFontProvider(engine, font)) { }

        /// <summary>
        /// Creates a TextShaper with custom font provider.
        /// NOTE: In most cases, prefer OpenTypeFonts.GetTextShaper() over creating
        /// instances directly. It provides a thread-local cached instance and avoids
        /// duplicate caches across the codebase.
        /// </summary>
        public TextShaper(IFontProvider fontProvider)
        {
            if (fontProvider == null)
                throw new ArgumentNullException("fontProvider");
            if (fontProvider.PrimaryFont == null)
                throw new ArgumentException("Primary font cannot be null in font provider", "fontProvider");

            var gposTable = fontProvider.PrimaryFont.GposTable;  // Force load now - thread-safe via TableLoader

            _fontProvider = fontProvider;
            _emojiFontProvider = fontProvider as IEmojiFontProvider;
            _primaryFont = fontProvider.PrimaryFont;

            // Initialize processors with primary font
            _kerningProvider = new KerningProvider(_primaryFont);
            _markToBaseProvider = new MarkToBaseProvider(_primaryFont);
            _singleAdjustmentProvider = new SingleAdjustmentProvider(_primaryFont);
            _primaryGsub = new GsubPipeline(_primaryFont);
        }

        #region Font Tracking API

        /// <summary>
        /// Gets all fonts used in the last shaping operation.
        /// Used for subsetting and PDF embedding when text uses multiple fonts.
        /// </summary>
        public IEnumerable<OpenTypeFont> GetUsedFonts()
        {
            return _usedFonts;
        }

        /// <summary>
        /// Resets font tracking state. Called automatically at the start of each
        /// shaping operation — Shape(), ExtractCharWidths(), ShapeLight().
        ///
        /// The primary font is registered immediately with FontId 0, regardless of
        /// whether it ends up contributing any glyphs. This preserves the invariant
        /// that FontId 0 always refers to the primary font — without it, a string that
        /// uses only fallback glyphs (e.g. pure CJK text against a Latin primary) would
        /// leave the primary out of _usedFonts entirely, and the first fallback would
        /// end up with FontId 0.
        /// </summary>
        private void ResetFontTracking()
        {
            _usedFonts.Clear();
            _fontToIdMap.Clear();

            // Reserve FontId 0 for the primary font, even before any glyphs are mapped.
            _usedFonts.Add(_primaryFont);
            _fontToIdMap[_primaryFont] = 0;
        }

        /// <summary>
        /// Gets or registers a font ID for tracking.
        /// Returns: 0 for primary font, 1+ for fallback fonts.
        /// </summary>
        private byte GetOrRegisterFontId(OpenTypeFont font)
        {
            byte fontId;
            if (_fontToIdMap.TryGetValue(font, out fontId))
            {
                return fontId;
            }

            fontId = (byte)_usedFonts.Count;
            _usedFonts.Add(font);
            _fontToIdMap[font] = fontId;
            return fontId;
        }

        #endregion

        #region Single-line Shaping

        /// <summary>
        /// Shape text using default options (ligatures + kerning).
        /// </summary>
        /// <param name="text">Text to shape</param>
        /// <returns>Shaped text with positioned glyphs</returns>
        public ShapedText Shape(string text)
        {
            return Shape(text, ShapingOptions.Default);
        }

        /// <summary>
        /// Shape text with specified options.
        /// Note: Newline characters (\n, \r, \r\n) are treated as regular characters.
        /// For multi-line text, use ShapeLines() method instead.
        /// </summary>
        /// <param name="text">Text to shape</param>
        /// <param name="options">Shaping options</param>
        /// <returns>Shaped text with positioned glyphs</returns>
        public ShapedText Shape(string text, ShapingOptions options)
        {
            ResetFontTracking();

            if (string.IsNullOrEmpty(text))
            {
                return new ShapedText
                {
                    OriginalText = text ?? string.Empty,
                    Glyphs = new ShapedGlyph[0]
                };
            }

            if (options == null)
            {
                options = ShapingOptions.Default;
            }

            // Phase 1: Map characters to glyphs (with font fallback support)
            var glyphs = MapToGlyphs(text);

            // Phase 2: Apply GSUB substitutions (if enabled) - each font's run with its own GSUB
            if (options.ApplySubstitutions)
            {
                glyphs = ApplyGsubSubstitutions(glyphs, options);
            }

            // Phase 3: Apply GPOS positioning (if enabled) - ONLY on primary font glyphs
            if (options.ApplyPositioning)
            {
                ApplyPositioning(glyphs, options);
            }

            // Phase 4: Build result
            var fontUnitsPerEm = BuildFontUnitsPerEm();
            var fontLineHeights = BuildFontLineHeights();
            return new ShapedText
            {
                OriginalText = text,
                Glyphs = glyphs.ToArray(),
                FontUnitsPerEm = fontUnitsPerEm,
                FontLineHeights = fontLineHeights
            };
        }

        /// <summary>
        /// Extracts character widths and returns a new array.
        /// For repeated calls, consider using ExtractCharWidths(text, fontSize, options, targetArray) 
        /// to avoid allocations.
        /// </summary>
        public double[] ExtractCharWidths(string text, float fontSize, ShapingOptions options)
        {
            var charWidths = new double[text.Length];

            if (string.IsNullOrEmpty(text))
            {
                return charWidths;
            }

            ExtractCharWidthsCore(text, fontSize, options, charWidths);
            return charWidths;
        }

        /// <summary>
        /// Extracts character widths into a pre-allocated target array to avoid new allocations.
        /// Writes widths for the first text.Length positions; caller must ensure targetArray.Length >= text.Length.
        /// </summary>
        /// <param name="text">The text to measure</param>
        /// <param name="fontSize">Font size in points</param>
        /// <param name="options">Shaping options</param>
        /// <param name="targetArray">Pre-allocated array to write widths into (must be large enough)</param>
        public void ExtractCharWidths(string text, float fontSize, ShapingOptions options, double[] targetArray)
        {
            if (string.IsNullOrEmpty(text))
            {
                return;
            }

            if (targetArray == null || targetArray.Length < text.Length)
            {
                throw new ArgumentException(
                    string.Format("Target array must be at least as large as text length ({0})", text.Length),
                    "targetArray");
            }

            ExtractCharWidthsCore(text, fontSize, options, targetArray);
        }

        /// <summary>
        /// Core implementation that extracts char widths into provided buffer.
        /// OPTIMIZED: Avoids creating ShapedText object and copying glyphs to array.
        /// Works directly with List&lt;ShapedGlyph&gt; for better memory efficiency.
        /// </summary>
        private void ExtractCharWidthsCore(string text, float fontSize, ShapingOptions options, double[] targetArray)
        {
            ResetFontTracking();

            // Clear only the portion we will use
            Array.Clear(targetArray, 0, text.Length);

            // Phase 1: Map characters to glyphs
            var glyphs = MapToGlyphs(text);

            // Phase 2: Apply GSUB substitutions (if enabled)
            if (options.ApplySubstitutions)
            {
                glyphs = ApplyGsubSubstitutions(glyphs, options);
            }

            // Phase 3: Apply GPOS positioning (if enabled)
            if (options.ApplyPositioning)
            {
                ApplyPositioning(glyphs, options);
            }

            // Phase 4: Extract widths - must handle multi-font glyphs
            foreach (var glyph in glyphs)
            {
                int charIndex = glyph.ClusterIndex;
                if (charIndex >= 0 && charIndex < text.Length)
                {
                    // Get the font for this glyph
                    OpenTypeFont font = _usedFonts[glyph.FontId];
                    double scaleFactor = fontSize / font.HeadTable.UnitsPerEm;

                    targetArray[charIndex] += glyph.XAdvance * scaleFactor;
                }
            }
        }

        #endregion

        #region Phase 1: Character to Glyph Mapping

        /// <summary>
        /// Maps characters to glyphs using the cmap table.
        /// CORRECTLY handles surrogate pairs for emoji and supplementary plane characters.
        /// Supports multi-font fallback via IFontProvider.
        ///
        /// A character that attaches to the preceding one in an emoji sequence (see
        /// <see cref="IsClusterExtender"/>) is looked up in the font of the preceding glyph first,
        /// so that a whole sequence lands in one font and that font's GSUB can join it. One of
        /// them that no font can show, and that is invisible by definition, is folded into the
        /// preceding glyph instead of becoming a .notdef box.
        /// </summary>
        private List<ShapedGlyph> MapToGlyphs(string text)
        {
            var glyphs = new List<ShapedGlyph>(text.Length);
            OpenTypeFont previousFont = null;

            int i = 0;
            while (i < text.Length)
            {
                uint codePoint;
                int charCount;
                DecodeCodePoint(text, i, out codePoint, out charCount);

                OpenTypeFont font;
                ushort glyphId;
                if (!TryResolveGlyph(codePoint, previousFont, out font, out glyphId))
                {
                    if (TryFoldIntoPrevious(glyphs, charCount))
                    {
                        i += charCount;
                        continue;
                    }

                    _fontProvider.TryGetGlyphFont(codePoint, out font, out glyphId);
                }

                // Unicode Variation Sequence lookahead: if the next code point is a variation
                // selector, check whether (codePoint, selector) is a registered sequence in the
                // SAME font that resolved the base character. Variation sequences are font-specific
                // data (cmap format 14), so this is checked directly against that font's own
                // CmapTable rather than routed back through the fallback provider.
                int nextIndex = i + charCount;
                if (nextIndex < text.Length)
                {
                    uint nextCodePoint;
                    int nextCharCount;
                    DecodeCodePoint(text, nextIndex, out nextCodePoint, out nextCharCount);

                    if (IsVariationSelector(nextCodePoint))
                    {
                        ushort variantGlyphId;
                        if (font.CmapTable.TryGetGlyphId(codePoint, nextCodePoint, out variantGlyphId))
                        {
                            // Registered sequence: consume both the base character and the
                            // selector into this single glyph.
                            glyphId = variantGlyphId;
                            charCount += nextCharCount;
                        }
                        // Not a registered sequence: leave the selector unconsumed - it is mapped on
                        // its own in the next loop iteration (normally to .notdef, since variation
                        // selectors have no ordinary cmap entry of their own).
                    }
                }

                // Get font ID for multi-font tracking
                byte fontId = GetOrRegisterFontId(font);

                // Get advance width from the font that contains this glyph
                var hmtxTable = font.HmtxTable;
                var baseAdvance = (short)hmtxTable.GetAdvanceWidth(glyphId);

                glyphs.Add(new ShapedGlyph
                {
                    GlyphId = glyphId,
                    BaseAdvance = baseAdvance,
                    XAdvance = baseAdvance,
                    YAdvance = 0,
                    XOffset = 0,
                    YOffset = 0,
                    ClusterIndex = (ushort)i,
                    CharCount = (byte)charCount,
                    FontId = fontId  // Track which font this glyph comes from
                });

                previousFont = font;
                i += charCount;
            }

            return glyphs;
        }

        /// <summary>
        /// Resolves the font and glyph for a code point. A cluster extender is looked up in the
        /// font of the preceding glyph first; any other code point goes to the font provider.
        /// Returns false for an invisible cluster extender that no font can show: the caller
        /// folds it into the preceding glyph instead of giving it a glyph of its own.
        /// Shared by the horizontal and the vertical mapping.
        /// </summary>
        private bool TryResolveGlyph(uint codePoint, OpenTypeFont previousFont, out OpenTypeFont font, out ushort glyphId)
        {
            if (previousFont != null && IsClusterExtender(codePoint))
            {
                if (TryGetClusterExtenderGlyph(codePoint, previousFont, out font, out glyphId))
                    return true;

                if (IsInvisibleClusterExtender(codePoint))
                    return false;
            }

            // Use font provider to find glyph (with fallback support)
            _fontProvider.TryGetGlyphFont(codePoint, out font, out glyphId);
            return true;
        }

        /// <summary>
        /// Finds the glyph for a cluster extender in the font of the glyph it attaches to, or,
        /// for one that is visible on its own, in the provider's emoji font.
        /// </summary>
        private bool TryGetClusterExtenderGlyph(uint codePoint, OpenTypeFont previousFont, out OpenTypeFont font, out ushort glyphId)
        {
            if (previousFont.CmapTable.TryGetGlyphId(codePoint, out glyphId) && glyphId != 0)
            {
                font = previousFont;
                return true;
            }

            // An invisible extender is not worth a switch to the emoji font: it would draw
            // nothing there either, and would split the run of the preceding font.
            if (_emojiFontProvider != null
                && !IsInvisibleClusterExtender(codePoint)
                && _emojiFontProvider.TryGetEmojiGlyph(codePoint, out font, out glyphId))
            {
                return true;
            }

            font = null;
            glyphId = 0;
            return false;
        }

        /// <summary>
        /// Adds the characters of an invisible extender to the preceding glyph's cluster, so they
        /// are accounted for without a glyph of their own. Fails when the preceding glyph cannot
        /// take more characters.
        /// </summary>
        private static bool TryFoldIntoPrevious(List<ShapedGlyph> glyphs, int charCount)
        {
            var last = glyphs.Count - 1;
            var previous = glyphs[last];
            if (previous.CharCount + charCount > byte.MaxValue)
                return false;

            previous.CharCount = (byte)(previous.CharCount + charCount);
            glyphs[last] = previous;
            return true;
        }

        /// <summary>
        /// True if <paramref name="codePoint"/> attaches to the preceding character in an emoji
        /// sequence: zero width joiner, variation selectors, skin tone modifiers, the combining
        /// enclosing keycap and tag characters.
        /// </summary>
        private static bool IsClusterExtender(uint codePoint)
        {
            return IsInvisibleClusterExtender(codePoint)
                || (codePoint >= 0x1F3FB && codePoint <= 0x1F3FF)   // Skin tone modifiers
                || codePoint == 0x20E3;                             // Combining enclosing keycap
        }

        /// <summary>
        /// True for the cluster extenders that are default ignorable in Unicode, and so never
        /// drawn when no font gives them a glyph: zero width joiner, variation selectors and tags.
        /// </summary>
        private static bool IsInvisibleClusterExtender(uint codePoint)
        {
            return codePoint == 0x200D                                  // Zero width joiner
                || IsVariationSelector(codePoint)
                || (codePoint >= 0xE0020 && codePoint <= 0xE007F);      // Tags
        }

        /// <summary>
        /// Decodes the Unicode code point starting at <paramref name="index"/>, correctly combining
        /// a valid UTF-16 surrogate pair into a single supplementary-plane code point. Lone/invalid
        /// surrogates decode as .notdef (code point 0) and consume 1 char - matching MapToGlyphs'
        /// original surrogate handling exactly, so this is a pure refactor of that logic, reusable
        /// for lookahead.
        /// </summary>
        private static void DecodeCodePoint(string text, int index, out uint codePoint, out int charCount)
        {
            if (index < text.Length - 1 && char.IsHighSurrogate(text[index]))
            {
                char high = text[index];
                char low = text[index + 1];

                if (char.IsLowSurrogate(low))
                {
                    // Valid pair - convert to code point
                    codePoint = (uint)char.ConvertToUtf32(high, low);
                    charCount = 2;
                }
                else
                {
                    // Invalid surrogate pair - treat as .notdef and skip high surrogate
                    codePoint = 0;
                    charCount = 1;
                }
            }
            else if (char.IsSurrogate(text[index]))
            {
                // Lone surrogate (invalid) - treat as .notdef
                codePoint = 0;
                charCount = 1;
            }
            else
            {
                // Normal BMP character
                codePoint = text[index];
                charCount = 1;
            }
        }

        /// <summary>
        /// True if <paramref name="codePoint"/> is a Unicode variation selector - either in the BMP
        /// block (U+FE00-FE0F) or the supplementary-plane block (U+E0100-E01EF, always encoded as a
        /// surrogate pair in UTF-16).
        /// </summary>
        private static bool IsVariationSelector(uint codePoint)
        {
            return (codePoint >= 0xFE00 && codePoint <= 0xFE0F)
                || (codePoint >= 0xE0100 && codePoint <= 0xE01EF);
        }

        #endregion

        #region Phase 2: GSUB Substitutions

        /// <summary>
        /// Applies GSUB substitutions (ligatures, contextual alternates, etc.).
        /// Glyphs are substituted per run: each maximal sequence of adjacent glyphs from the same
        /// font goes through that font's own GSUB table, in place, so the glyphs stay in text order
        /// and no substitution (a ligature, say) reaches across a run of another font.
        /// </summary>
        /// <remarks>
        /// Known limitation: <see cref="ShapingOptions.Script"/> and <see cref="ShapingOptions.Language"/>
        /// apply to the whole text, so a fallback run (Arabic or CJK, say) is looked up with the
        /// primary text's script. A font without that script falls back to its default LangSys,
        /// or gets no features at all.
        /// </remarks>
        private List<ShapedGlyph> ApplyGsubSubstitutions(List<ShapedGlyph> glyphs, ShapingOptions options)
        {
            if (options.GsubFeatures == null || options.GsubFeatures.Count == 0)
            {
                return glyphs;
            }

            // Quick check: If all glyphs are from primary font, process directly
            bool hasNonPrimaryGlyphs = false;
            foreach (var g in glyphs)
            {
                if (g.FontId != 0)
                {
                    hasNonPrimaryGlyphs = true;
                    break;
                }
            }

            if (!hasNonPrimaryGlyphs)
            {
                // All glyphs are primary - process directly (optimization)
                return _primaryGsub.HasGsub ? _primaryGsub.Apply(glyphs, options) : glyphs;
            }

            // Mixed fonts: substitute each run of same-font glyphs with its own font's GSUB.
            var result = new List<ShapedGlyph>(glyphs.Count);
            int runStart = 0;
            while (runStart < glyphs.Count)
            {
                byte fontId = glyphs[runStart].FontId;
                int runEnd = runStart + 1;
                while (runEnd < glyphs.Count && glyphs[runEnd].FontId == fontId)
                {
                    runEnd++;
                }

                var pipeline = GetGsubPipeline(fontId);
                if (pipeline.HasGsub)
                {
                    result.AddRange(pipeline.Apply(glyphs.GetRange(runStart, runEnd - runStart), options));
                }
                else
                {
                    for (int i = runStart; i < runEnd; i++)
                    {
                        result.Add(glyphs[i]);
                    }
                }

                runStart = runEnd;
            }

            return result;
        }

        /// <summary>
        /// Returns the GSUB pipeline for the font registered under <paramref name="fontId"/>,
        /// creating and caching it the first time a fallback font needs one.
        /// </summary>
        private GsubPipeline GetGsubPipeline(byte fontId)
        {
            if (fontId == 0)
            {
                return _primaryGsub;
            }

            var font = _usedFonts[fontId];
            if (!_fallbackGsub.TryGetValue(font, out var pipeline))
            {
                pipeline = new GsubPipeline(font);
                _fallbackGsub[font] = pipeline;
            }
            return pipeline;
        }

        #endregion

        #region Phase 3: Positioning

        /// <summary>
        /// Applies positioning adjustments (kerning, mark positioning, etc.).
        /// IMPORTANT: Only processes glyphs from primary font (FontId == 0).
        /// Order matters: Single adjustments → Kerning → Mark positioning
        /// </summary>
        private void ApplyPositioning(List<ShapedGlyph> glyphs, ShapingOptions options)
        {
            if (!options.ApplyPositioning)
            {
                return;
            }

            bool applyAllFeatures = options.GposFeatures == null || options.GposFeatures.Count == 0;

            // Phase 1: Single Adjustment (GPOS Type 1) - primary font only
            ApplySingleAdjustment(glyphs, options);

            // Phase 2: Kerning (GPOS Type 2 / kern table) - primary font only
            if (applyAllFeatures || (options.GposFeatures != null && options.GposFeatures.Contains("kern")))
            {
                ApplyKerning(glyphs, options);
            }

            // Phase 3: Mark-to-Base positioning (GPOS Type 4) - primary font only
            if (applyAllFeatures || (options.GposFeatures != null && options.GposFeatures.Contains("mark")))
            {
                _markToBaseProvider.ApplyMarkPositioning(glyphs, options.Script, options.Language);
            }
        }

        /// <summary>
        /// Applies single glyph adjustments from GPOS Lookup Type 1.
        /// Only applies to primary font glyphs (FontId == 0).
        /// </summary>
        private void ApplySingleAdjustment(List<ShapedGlyph> glyphs, ShapingOptions options)
        {
            List<string> features = options.GposFeatures; // null is treated as no features

            for (int i = 0; i < glyphs.Count; i++)
            {
                // Skip fallback font glyphs
                if (glyphs[i].FontId != 0)
                    continue;

                ushort glyphId = glyphs[i].GlyphId;

                if (_singleAdjustmentProvider.TryGetAdjustment(glyphId, features, options.Script, options.Language, out var valueRecord))
                {
                    var glyph = glyphs[i];

                    if (valueRecord.XPlacement != 0)
                        glyph.XOffset += valueRecord.XPlacement;
                    if (valueRecord.YPlacement != 0)
                        glyph.YOffset += valueRecord.YPlacement;
                    if (valueRecord.XAdvance != 0)
                        glyph.XAdvance += valueRecord.XAdvance;
                    if (valueRecord.YAdvance != 0)
                        glyph.YAdvance += valueRecord.YAdvance;

                    glyphs[i] = glyph;
                }
            }
        }

        /// <summary>
        /// Applies kerning adjustments to glyph pairs.
        /// Only kerns between primary font glyphs (FontId == 0).
        /// </summary>
        private void ApplyKerning(List<ShapedGlyph> glyphs, ShapingOptions options)
        {
            for (int i = 1; i < glyphs.Count; i++)
            {
                // Only kern if BOTH glyphs are from primary font
                if (glyphs[i - 1].FontId != 0 || glyphs[i].FontId != 0)
                    continue;

                ushort leftGlyph = glyphs[i - 1].GlyphId;
                ushort rightGlyph = glyphs[i].GlyphId;

                short kernValue = _kerningProvider.GetKerning(leftGlyph, rightGlyph, options.Script, options.Language);

                if (kernValue != 0)
                {
                    var glyph = glyphs[i - 1];
                    glyph.XAdvance += kernValue;
                    glyphs[i - 1] = glyph;
                }
            }
        }

        #endregion


        #region Multi-line Support

        /// <summary>
        /// Shape multi-line text (handles \n, \r, \r\n).
        /// Returns one ShapedText per line.
        /// </summary>
        public ShapedText[] ShapeLines(string text, ShapingOptions options = null)
        {
            if (string.IsNullOrEmpty(text))
            {
                return new ShapedText[0];
            }

            var lines = text.Split(new[] { "\r\n", "\r", "\n" }, StringSplitOptions.None);
            var result = new ShapedText[lines.Length];

            for (int i = 0; i < lines.Length; i++)
            {
                result[i] = Shape(lines[i], options);
            }

            return result;
        }

        #endregion

        #region Light Shaping Pipeline

        /// <summary>
        /// Shapes text into lightweight GlyphWidth structs optimized for text measurement.
        /// </summary>
        public ShapedLightText ShapeLight(string text, ShapingOptions options = null)
        {
            ResetFontTracking();

            if (string.IsNullOrEmpty(text))
            {
                return new ShapedLightText
                {
                    Glyphs = new GlyphWidth[0],
                    FontUnitsPerEm = new ushort[] { _primaryFont.HeadTable.UnitsPerEm }
                };
            }

            if (options == null)
                options = ShapingOptions.Default;

            var glyphs = MapToGlyphs(text);

            if (options.ApplySubstitutions)
            {
                glyphs = ApplyGsubSubstitutions(glyphs, options);
            }

            if (options.ApplyPositioning)
            {
                ApplyKerningOnly(glyphs, options);
            }

            return new ShapedLightText
            {
                Glyphs = ExtractGlyphWidths(glyphs),
                FontUnitsPerEm = BuildFontUnitsPerEm()
            };
        }

        /// <summary>
        /// Gets the UnitsPerEm for each font used in the last shaping operation.
        /// Indexed by FontId. Must be called after Shape/ShapeLight and before ResetFontTracking.
        /// </summary>
        public ushort[] GetFontUnitsPerEm()
        {
            return BuildFontUnitsPerEm();
        }

        private void ApplyKerningOnly(List<ShapedGlyph> glyphs, ShapingOptions options)
        {
            for (int i = 1; i < glyphs.Count; i++)
            {
                // Only kern primary font glyphs
                if (glyphs[i - 1].FontId != 0 || glyphs[i].FontId != 0)
                    continue;

                ushort leftGlyph = glyphs[i - 1].GlyphId;
                ushort rightGlyph = glyphs[i].GlyphId;

                short kernValue = _kerningProvider.GetKerning(leftGlyph, rightGlyph, options.Script, options.Language);

                if (kernValue != 0)
                {
                    var glyph = glyphs[i - 1];
                    glyph.XAdvance += kernValue;
                    glyphs[i - 1] = glyph;
                }
            }
        }

        private GlyphWidth[] ExtractGlyphWidths(List<ShapedGlyph> glyphs)
        {
            var result = new GlyphWidth[glyphs.Count];

            for (int i = 0; i < glyphs.Count; i++)
            {
                var g = glyphs[i];
                result[i] = new GlyphWidth
                {
                    XAdvance = (ushort)g.XAdvance,
                    ClusterIndex = g.ClusterIndex,
                    CharCount = g.CharCount,
                    FontId = g.FontId
                };
            }

            return result;
        }

        #endregion

        #region Font Metrics

        /// <summary>
        /// Gets single line spacing (baseline-to-baseline distance).
        /// </summary>
        public float GetLineHeightInPoints(float fontSize)
        {
            if (_primaryFont.Os2Table.UseTypoMetrics)
            {
                var typoAscent = _primaryFont.Os2Table.sTypoAscender;
                var typoDescent = _primaryFont.Os2Table.sTypoDescender;
                var typoLineGap = _primaryFont.Os2Table.sTypoLineGap;
                float em = _primaryFont.HeadTable.UnitsPerEm;
                float lineHeight = typoAscent - typoDescent + typoLineGap;
                return (lineHeight / em) * fontSize;
            }
            else
            {
                return GetFontHeightInPoints(fontSize);
            }
        }

        /// <summary>
        /// Calculates the total height of the font, in points.
        /// </summary>
        public float GetFontHeightInPoints(float fontSize)
        {
            var ascent = _primaryFont.Os2Table.usWinAscent;
            var descent = _primaryFont.Os2Table.usWinDescent;
            var em = _primaryFont.HeadTable.UnitsPerEm;

            return (ascent + descent) * (fontSize / em);
        }

        /// <summary>
        /// Calculates the distance from the top of the font's bounding box to the baseline.
        /// </summary>
        /// <param name="fontSize">The font size, in points, for which to calculate the baseline position. Must be a positive value.</param>
        /// <returns>The distance, in points, from the top of the font's bounding box to the baseline for the given font size.</returns>
        public float GetAscentInPoints(float fontSize)
        {
            var ascent = _primaryFont.Os2Table.UseTypoMetrics
                ? (float)_primaryFont.Os2Table.sTypoAscender
                : _primaryFont.Os2Table.usWinAscent;

            var em = _primaryFont.HeadTable.UnitsPerEm;
            return ascent * (fontSize / em);
        }

        /// <summary>
        /// Calculates the font descent in points.
        /// </summary>
        public float GetDescentInPoints(float fontSize)
        {
            var descent = _primaryFont.Os2Table.UseTypoMetrics
                ? (float)Math.Abs(_primaryFont.Os2Table.sTypoDescender)
                : _primaryFont.Os2Table.usWinDescent;

            var em = _primaryFont.HeadTable.UnitsPerEm;
            return descent * (fontSize / em);
        }

        #endregion

        /// <summary>
        /// Builds a UnitsPerEm lookup array indexed by FontId.
        /// Must be called after shaping when _usedFonts is populated.
        /// </summary>
        private ushort[] BuildFontUnitsPerEm()
        {
            if (_usedFonts.Count == 0)
                return new ushort[] { _primaryFont.HeadTable.UnitsPerEm };

            var result = new ushort[_usedFonts.Count];
            for (int i = 0; i < _usedFonts.Count; i++)
            {
                result[i] = _usedFonts[i].HeadTable.UnitsPerEm;
            }
            return result;
        }

        /// <summary>
        /// Builds a line height lookup array (in design units) indexed by FontId.
        /// Uses the same metric selection logic as GetLineHeightInPoints:
        /// if USE_TYPO_METRICS is set, uses sTypoAscender - sTypoDescender + sTypoLineGap;
        /// otherwise uses usWinAscent + usWinDescent.
        /// </summary>
        private int[] BuildFontLineHeights()
        {
            if (_usedFonts.Count == 0)
                return new int[] { GetLineHeightDesignUnits(_primaryFont) };

            var result = new int[_usedFonts.Count];
            for (int i = 0; i < _usedFonts.Count; i++)
            {
                result[i] = GetLineHeightDesignUnits(_usedFonts[i]);
            }
            return result;
        }

        /// <summary>
        /// Gets the line height in design units for a font, using the same
        /// metric selection as GetLineHeightInPoints.
        /// </summary>
        private static int GetLineHeightDesignUnits(OpenTypeFont font)
        {
            if (font.Os2Table.UseTypoMetrics)
            {
                return font.Os2Table.sTypoAscender
                     - font.Os2Table.sTypoDescender
                     + font.Os2Table.sTypoLineGap;
            }
            else
            {
                return font.Os2Table.usWinAscent
                     + font.Os2Table.usWinDescent;
            }
        }
    }
}