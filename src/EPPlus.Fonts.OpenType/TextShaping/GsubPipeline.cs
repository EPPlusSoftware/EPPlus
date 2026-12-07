/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/07/2026         EPPlus Software AB           GSUB processors for one font, moved out of TextShaper
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.TextShaping.Contextual;
using EPPlus.Fonts.OpenType.TextShaping.Ligatures;
using EPPlus.Fonts.OpenType.TextShaping.Substitutions;
using OfficeOpenXml.Interfaces.Fonts;
using System.Collections.Generic;

namespace EPPlus.Fonts.OpenType.TextShaping
{
    /// <summary>
    /// The GSUB substitutions of one font, applied in a fixed order: multiple, single, chaining
    /// contextual and ligatures. A shaper keeps one for its primary font and creates one per
    /// fallback font that contributes glyphs, so each font's glyphs are substituted with that
    /// font's own GSUB table.
    /// </summary>
    internal class GsubPipeline
    {
        private readonly SingleSubstitutionProcessor _singleSubstitutionProcessor;
        private readonly MultipleSubstitutionProcessor _multipleSubstitutionProcessor;
        private readonly LigatureProcessor _ligatureProcessor;
        private readonly ChainingContextualProcessor _chainingContextualProcessor;

        public GsubPipeline(OpenTypeFont font)
        {
            HasGsub = font.GsubTable != null;
            _singleSubstitutionProcessor = new SingleSubstitutionProcessor(font);
            _multipleSubstitutionProcessor = new MultipleSubstitutionProcessor(font);
            _ligatureProcessor = new LigatureProcessor(font);
            _chainingContextualProcessor = new ChainingContextualProcessor(font, _singleSubstitutionProcessor, _ligatureProcessor);
        }

        /// <summary>
        /// True if the font has a GSUB table. Without one, <see cref="Apply"/> changes nothing.
        /// </summary>
        public bool HasGsub { get; }

        /// <summary>
        /// Applies the GSUB substitutions in <paramref name="options"/> to glyphs that all come
        /// from this pipeline's font.
        /// </summary>
        public List<ShapedGlyph> Apply(List<ShapedGlyph> glyphs, ShapingOptions options)
        {
            // Phase 1: Multiple Substitution (Type 2) - one glyph expanding into several. Applied
            // first, before anything that narrows the glyph list (Type 1/4/6), matching how fonts
            // typically use it for "ccmp" decomposition ahead of other substitution/positioning.
            if (options.GsubFeatures != null && options.GsubFeatures.Count > 0)
            {
                glyphs = _multipleSubstitutionProcessor.ApplySubstitutions(glyphs, options.GsubFeatures, options.Script, options.Language);
            }

            // Phase 2: Single Substitution (Type 1)
            if (options.GsubFeatures != null && options.GsubFeatures.Count > 0)
            {
                glyphs = _singleSubstitutionProcessor.ApplySubstitutions(glyphs, options.GsubFeatures, options.Script, options.Language);
            }

            // Phase 3: Chaining Contextual Substitution (Type 6) - once per active feature tag,
            // not just "liga". A font can define calt/clig/rlig contextual rules too.
            if (options.GsubFeatures != null)
            {
                foreach (var tag in options.GsubFeatures)
                {
                    glyphs = _chainingContextualProcessor.ApplyContextualSubstitutions(glyphs, tag, options.Script, options.Language);
                }
            }

            // Phase 4: Ligatures (Type 4, including Type 7 extension-wrapped) - across every
            // active feature tag (liga, dlig, clig, ...), not just "liga".
            if (options.GsubFeatures != null && options.GsubFeatures.Count > 0)
            {
                _ligatureProcessor.ApplyLigaturesInPlace(glyphs, options.GsubFeatures, options.Script, options.Language);
            }

            return glyphs;
        }
    }
}
