/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/
  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  01/20/2025         EPPlus Software AB           Initial implementation
  12/04/2026         EPPlus Software AB           Lookups cached per feature, copy glyphs only on substitution
  12/04/2026         EPPlus Software AB           Positions skipped when no rule's first input glyph matches
  12/07/2026         EPPlus Software AB           Ligature CharCount is the sum of its components'
                                                  CharCount; FontId kept on substituted glyphs
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Lookups;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Scripts;
using EPPlus.Fonts.OpenType.Tables.Gsub;
using EPPlus.Fonts.OpenType.Tables.Gsub.Data.Lookups;
using EPPlus.Fonts.OpenType.TextShaping.Ligatures;
using EPPlus.Fonts.OpenType.TextShaping.Substitutions;
using OfficeOpenXml.Interfaces.Fonts;
using System.Collections.Generic;

namespace EPPlus.Fonts.OpenType.TextShaping.Contextual
{
    internal class ChainingContextualProcessor
    {
        private readonly OpenTypeFont _font;
        private readonly SingleSubstitutionProcessor _singleSubstProcessor;
        private readonly LigatureProcessor _ligatureProcessor;

        // Feature tag + script + language -> the Type 6 lookups to apply. The result only depends
        // on the font, so it is resolved once instead of on every Shape call (which walked every
        // FeatureRecord and built a new list and HashSet each time).
        private readonly Dictionary<ScriptLanguageKey, List<LookupTable>> _lookupCache =
            new Dictionary<ScriptLanguageKey, List<LookupTable>>();

        // Per lookup: its Format 3 rules, and the glyphs any of them accepts as first input glyph.
        private readonly Dictionary<LookupTable, PreparedLookup> _preparedLookups =
            new Dictionary<LookupTable, PreparedLookup>();

        private sealed class PreparedLookup
        {
            internal ChainingContextualSubstFormat3[] Rules;

            // True for every glyph id that is in the first input coverage of at least one rule.
            // A rule can only match at a position whose glyph is in its first input coverage, so
            // positions outside this set are skipped without trying any rule. Null when the set
            // could not be built; every position is then tried.
            internal bool[] FirstInput;
        }

        public ChainingContextualProcessor(
            OpenTypeFont font,
            SingleSubstitutionProcessor singleSubstProcessor,
            LigatureProcessor ligatureProcessor)
        {
            _font = font;
            _singleSubstProcessor = singleSubstProcessor;
            _ligatureProcessor = ligatureProcessor;
        }

        /// <summary>
        /// Applies chaining contextual substitutions for a specific feature, restricted to the
        /// FeatureRecords reachable from the given script and language.
        /// </summary>
        /// <param name="script">
        /// OpenType script tag (e.g. "latn"). Pass null to fall back to unfiltered lookup, which
        /// reproduces the previous behavior for callers that have no script to give.
        /// </param>
        /// <param name="language">OpenType language-system tag, or null for the script's default.</param>
        internal List<ShapedGlyph> ApplyContextualSubstitutions(
            List<ShapedGlyph> glyphs,
            string featureTag,
            string script,
            string language)
        {
            var gsub = _font.GsubTable;
            if (gsub == null)
                return glyphs;

            // Find all Type 6 lookups for this feature
            var cacheKey = new ScriptLanguageKey(featureTag, script, language);
            if (!_lookupCache.TryGetValue(cacheKey, out var contextualLookups))
            {
                contextualLookups = FindContextualLookupsForFeature(gsub, featureTag, script, language);
                _lookupCache[cacheKey] = contextualLookups;
            }
            if (contextualLookups.Count == 0)
                return glyphs;

            // Apply each lookup in order
            foreach (var lookup in contextualLookups)
            {
                glyphs = ApplyContextualLookup(glyphs, lookup);
            }

            return glyphs;
        }

        /// <summary>
        /// Finds all Type 6 lookups associated with a feature tag, restricted to the
        /// FeatureRecords reachable from the given script and language. Two FeatureRecords can
        /// legitimately share a tag (one per script); the ScriptList/LangSys lookup is what tells
        /// them apart, since the tag alone does not.
        /// </summary>
        internal static List<LookupTable> FindContextualLookupsForFeature(
            GsubTable gsub, string featureTag, string script, string language)
        {
            var lookups = new List<LookupTable>();

            var activeIndices = ScriptFeatureResolver.GetActiveFeatureIndices(gsub.ScriptList, script, language);
            var featureRecords = gsub.FeatureList.FeatureRecords;
            int references = 0;

            for (int featureIndex = 0; featureIndex < featureRecords.Count; featureIndex++)
            {
                var featureRecord = featureRecords[featureIndex];

                if (featureRecord.FeatureTag.Value != featureTag)
                    continue;

                // null activeIndices means "no ScriptList to filter by" - keep every entry,
                // matching the previous behavior rather than discarding features we cannot resolve.
                if (activeIndices != null && !activeIndices.Contains(featureIndex))
                    continue;

                var feature = featureRecord.FeatureTable;

                foreach (var lookupIndex in feature.LookupListIndices)
                {
                    if (lookupIndex < gsub.LookupList.Lookups.Count)
                    {
                        var lookup = gsub.LookupList.Lookups[lookupIndex];

                        // The subtables of Type 6 and 7 lookups are examined here or when the
                        // lookup is applied, so count them.
                        if (lookup.LookupType == 6 || lookup.LookupType == 7)
                        {
                            references += System.Math.Max(1, lookup.SubTables?.Count ?? 0);
                            if (references > ShapingLimits.MaxSubtableReferences)
                                return lookups; // Malformed font: see ShapingLimits.
                        }

                        // Only Type 6 (Chaining Contextual) or Type 7 (Extension wrapping Type 6)
                        if (lookup.LookupType == 6)
                        {
                            lookups.Add(lookup);
                        }
                        else if (lookup.LookupType == 7)
                        {
                            // Check if extension wraps a Type 6
                            foreach (var subtable in lookup.SubTables)
                            {
                                if (subtable is ExtensionSubstSubTable ext &&
                                    ext.ExtensionLookupType == 6)
                                {
                                    lookups.Add(lookup);
                                    break;
                                }
                            }
                        }
                    }
                }
            }

            return lookups;
        }

        /// <summary>
        /// Applies a single chaining contextual lookup to the glyph sequence. Returns
        /// <paramref name="glyphs"/> itself when nothing matched; the list is copied only before
        /// the first substitution, so the input list is never modified.
        /// </summary>
        private List<ShapedGlyph> ApplyContextualLookup(List<ShapedGlyph> glyphs, LookupTable lookup)
        {
            var prepared = GetPreparedLookup(lookup);
            if (prepared.Rules.Length == 0)
                return glyphs;

            var firstInput = prepared.FirstInput;
            var result = glyphs;
            int i = 0;

            while (i < result.Count)
            {
                if (firstInput != null)
                {
                    ushort glyphId = result[i].GlyphId;
                    if (glyphId >= firstInput.Length || !firstInput[glyphId])
                    {
                        i++;
                        continue;
                    }
                }

                bool substituted = false;

                // Try each rule
                foreach (var contextual in prepared.Rules)
                {
                    // Try to match and apply contextual rule at position i
                    if (TryApplyContextualRule(result, i, contextual, out var newGlyphs, out int glyphsConsumed))
                    {
                        // Replace glyphs at position i with the result
                        if (ReferenceEquals(result, glyphs))
                            result = new List<ShapedGlyph>(glyphs);
                        result.RemoveRange(i, glyphsConsumed);
                        result.InsertRange(i, newGlyphs);

                        // Move past the substituted sequence
                        i += newGlyphs.Count;
                        substituted = true;
                        break;
                    }
                }

                if (!substituted)
                {
                    i++;
                }
            }

            return result;
        }

        private PreparedLookup GetPreparedLookup(LookupTable lookup)
        {
            if (_preparedLookups.TryGetValue(lookup, out var prepared))
                return prepared;

            var rules = new List<ChainingContextualSubstFormat3>();
            foreach (var subtable in lookup.SubTables)
            {
                if (subtable is ChainingContextualSubstFormat3 format3)
                {
                    rules.Add(format3);
                }
                else if (subtable is ExtensionSubstSubTable ext &&
                         ext.ExtendedSubTable is ChainingContextualSubstFormat3 extFormat3)
                {
                    rules.Add(extFormat3);
                }
            }

            prepared = new PreparedLookup
            {
                Rules = rules.ToArray(),
                FirstInput = BuildFirstInputSet(rules)
            };
            _preparedLookups[lookup] = prepared;
            return prepared;
        }

        private static bool[] BuildFirstInputSet(List<ChainingContextualSubstFormat3> rules)
        {
            var covered = new List<ushort[]>(rules.Count);
            int maxGlyphId = -1;
            foreach (var rule in rules)
            {
                // A rule without input glyphs never matches (see TryApplyContextualRule).
                if (rule.InputCoverages == null || rule.InputCoverages.Count == 0)
                    continue;

                var coverage = rule.InputCoverages[0];
                if (coverage == null)
                    return null;

                var glyphIds = coverage.GetCoveredGlyphs();
                covered.Add(glyphIds);
                foreach (var glyphId in glyphIds)
                {
                    if (glyphId > maxGlyphId)
                        maxGlyphId = glyphId;
                }
            }

            var set = new bool[maxGlyphId + 1];
            foreach (var glyphIds in covered)
            {
                foreach (var glyphId in glyphIds)
                {
                    set[glyphId] = true;
                }
            }
            return set;
        }

        /// <summary>
        /// Attempts to match and apply a contextual rule starting at the given position.
        /// </summary>
        private bool TryApplyContextualRule(
            List<ShapedGlyph> glyphs,
            int position,
            ChainingContextualSubstFormat3 rule,
            out List<ShapedGlyph> resultGlyphs,
            out int glyphsConsumed)
        {
            resultGlyphs = null;
            glyphsConsumed = 0;

            // 1. Check if we have enough glyphs for the complete context
            int backtrackCount = rule.BacktrackCoverages?.Count ?? 0;
            int inputCount = rule.InputCoverages?.Count ?? 0;
            int lookaheadCount = rule.LookaheadCoverages?.Count ?? 0;

            if (inputCount == 0)
                return false;

            // Check bounds
            if (position < backtrackCount)
                return false;

            if (position + inputCount + lookaheadCount > glyphs.Count)
                return false;

            // 2. Match backtrack context (in reverse order!)
            if (backtrackCount > 0)
            {
                for (int i = 0; i < backtrackCount; i++)
                {
                    int glyphPos = position - 1 - i;
                    var coverage = rule.BacktrackCoverages[i];

                    if (coverage.GetGlyphIndex(glyphs[glyphPos].GlyphId) < 0)
                        return false; // Backtrack mismatch
                }
            }

            // 3. Match input sequence
            for (int i = 0; i < inputCount; i++)
            {
                int glyphPos = position + i;
                var coverage = rule.InputCoverages[i];

                if (coverage.GetGlyphIndex(glyphs[glyphPos].GlyphId) < 0)
                    return false; // Input mismatch
            }

            // 4. Match lookahead context
            if (lookaheadCount > 0)
            {
                for (int i = 0; i < lookaheadCount; i++)
                {
                    int glyphPos = position + inputCount + i;
                    var coverage = rule.LookaheadCoverages[i];

                    if (coverage.GetGlyphIndex(glyphs[glyphPos].GlyphId) < 0)
                        return false; // Lookahead mismatch
                }
            }

            // 5. Context matches! Apply the substitution lookups
            var inputGlyphs = glyphs.GetRange(position, inputCount);

            foreach (var substRecord in rule.SubstLookupRecords)
            {
                if (substRecord.SequenceIndex >= inputCount)
                    continue; // Invalid record

                // Get the lookup to apply
                var gsub = _font.GsubTable;
                if (substRecord.LookupListIndex >= gsub.LookupList.Lookups.Count)
                    continue;

                var targetLookup = gsub.LookupList.Lookups[substRecord.LookupListIndex];

                // Apply the lookup to the input sequence
                inputGlyphs = ApplyReferencedLookup(inputGlyphs, targetLookup, substRecord.SequenceIndex);
            }

            resultGlyphs = inputGlyphs;
            glyphsConsumed = inputCount;
            return true;
        }

        /// <summary>
        /// Applies a referenced lookup (Type 1, Type 4, etc.) to a glyph sequence.
        /// </summary>
        private List<ShapedGlyph> ApplyReferencedLookup(
            List<ShapedGlyph> glyphs,
            LookupTable lookup,
            int startPosition)
        {
            // Get the actual lookup type (unwrap Extension if needed)
            ushort lookupType = lookup.LookupType;
            List<FontTableElement> subtables = lookup.SubTables;

            if (lookupType == 7 && subtables.Count > 0 && subtables[0] is ExtensionSubstSubTable ext)
            {
                lookupType = ext.ExtensionLookupType;
                subtables = new List<FontTableElement> { ext.ExtendedSubTable };
            }

            switch (lookupType)
            {
                case 1: // Single Substitution
                    return ApplySingleSubstitutionAtPosition(glyphs, subtables, startPosition);

                case 4: // Ligature Substitution
                    return ApplyLigatureSubstitutionAtPosition(glyphs, subtables, startPosition);

                default:
                    // Unsupported lookup type in contextual rule
                    return glyphs;
            }
        }

        /// <summary>
        /// Applies Type 1 Single Substitution at a specific position.
        /// </summary>
        private List<ShapedGlyph> ApplySingleSubstitutionAtPosition(
            List<ShapedGlyph> glyphs,
            List<FontTableElement> subtables,
            int position)
        {
            if (position >= glyphs.Count)
                return glyphs;

            foreach (var subtable in subtables)
            {
                if (subtable is SingleSubstSubTable singleSubst)
                {
                    ushort oldGlyphId = glyphs[position].GlyphId;

                    var newGlyphId = singleSubst.GetSubstitution(oldGlyphId);
                    if (newGlyphId > 0)
                    {
                        var result = new List<ShapedGlyph>(glyphs);
                        result[position] = CreateSubstitutedGlyph(glyphs[position], newGlyphId);
                        return result;
                    }
                }
            }

            return glyphs;
        }

        /// <summary>
        /// Applies Type 4 Ligature Substitution starting at a specific position.
        /// </summary>
        private List<ShapedGlyph> ApplyLigatureSubstitutionAtPosition(
            List<ShapedGlyph> glyphs,
            List<FontTableElement> subtables,
            int position)
        {
            if (position >= glyphs.Count)
                return glyphs;

            foreach (var subtable in subtables)
            {
                if (subtable is LigatureSubstSubTable ligSubtable)
                {
                    ushort firstGlyph = glyphs[position].GlyphId;

                    // Check coverage
                    int coverageIndex = ligSubtable.Coverage.GetGlyphIndex(firstGlyph);
                    if (coverageIndex < 0)
                        continue;

                    if (!ligSubtable.LigatureSets.TryGetValue(firstGlyph, out var ligatureSet))
                        continue;

                    if (ligatureSet?.Ligatures == null)
                        continue;

                    // Try each ligature
                    foreach (var ligature in ligatureSet.Ligatures)
                    {
                        int componentCount = 1 + (ligature.Components?.Length ?? 0);

                        if (position + componentCount > glyphs.Count)
                            continue;

                        // Check if components match
                        bool matches = true;
                        if (ligature.Components != null)
                        {
                            for (int i = 0; i < ligature.Components.Length; i++)
                            {
                                if (glyphs[position + 1 + i].GlyphId != ligature.Components[i])
                                {
                                    matches = false;
                                    break;
                                }
                            }
                        }

                        if (matches)
                        {
                            // Create ligature
                            var result = new List<ShapedGlyph>(glyphs);
                            var ligatureGlyph = CreateLigatureGlyph(glyphs, position, componentCount, ligature.LigatureGlyph);

                            result.RemoveRange(position, componentCount);
                            result.Insert(position, ligatureGlyph);

                            return result;
                        }
                    }
                }
            }

            return glyphs;
        }

        private ShapedGlyph CreateSubstitutedGlyph(ShapedGlyph original, ushort newGlyphId)
        {
            var baseAdvance = (short)_font.HmtxTable.GetAdvanceWidth(newGlyphId);

            return new ShapedGlyph
            {
                GlyphId = newGlyphId,
                BaseAdvance = baseAdvance,      // ← New base advance for substituted glyph
                XAdvance = baseAdvance,         // ← Reset to base (kerning will be reapplied)
                YAdvance = 0,
                XOffset = 0,
                YOffset = 0,
                ClusterIndex = original.ClusterIndex,
                CharCount = original.CharCount,
                FontId = original.FontId
            };
        }

        private ShapedGlyph CreateLigatureGlyph(
            List<ShapedGlyph> glyphs,
            int startIndex,
            int componentCount,
            ushort ligatureGlyphId)
        {
            var baseAdvance = (short)_font.HmtxTable.GetAdvanceWidth(ligatureGlyphId);
            var clusterIndex = glyphs[startIndex].ClusterIndex;

            return new ShapedGlyph
            {
                GlyphId = ligatureGlyphId,
                BaseAdvance = baseAdvance,      // ← Base advance for ligature
                XAdvance = baseAdvance,         // ← Will be adjusted by positioning
                YAdvance = 0,
                XOffset = 0,
                YOffset = 0,
                ClusterIndex = clusterIndex,
                CharCount = LigatureProcessor.SumCharCount(glyphs, startIndex, componentCount),
                FontId = glyphs[startIndex].FontId
            };
        }
    }
}