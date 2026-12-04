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
  12/03/2026         EPPlus Software AB           Pass the layout subsetting work limit
  12/04/2026         EPPlus Software AB           NotSupportedException for fonts without glyf outlines
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Subsetting.Processors;
using EPPlus.Fonts.OpenType.Tables;
using System;
using System.Collections.Generic;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Subsetting
{
    /// <summary>
    /// Orchestrates the process of creating a subset of an OpenType font.
    /// </summary>
    internal class SubsetFontBuilder
    {
        // The order of processors is critical: Discovery must precede Extraction and Rewriting.
        private static IEnumerable<IFontSubsetProcessor> Processors => new List<IFontSubsetProcessor>
        {
            // PHASE 1: DISCOVERY - Identify all required Glyph IDs (GIDs)
            new CmapSubsetProcessor(),      // Maps Unicode characters to initial GIDs
            new GsubSubsetProcessor(),      // Identifies additional GIDs needed for substitutions/ligatures
            new GposSubsetProcessor(),      // ← Processes glyph positioning (kerning, accents, etc.)

            // PHASE 2: DATA EXTRACTION - Retrieve glyph outlines and metrics
            new GlyfAndLocaSubsetProcessor(), 

            // PHASE 3: METADATA & TABLES - Update remaining font tables
            new MaxpSubsetProcessor(),
            new HeadSubsetProcessor(),
            new NameSubsetProcessor(),
            new HheaSubsetProcessor(),
            new HmtxSubsetProcessor(),
            new VheaSubsetProcessor(),
            new VmtxSubsetProcessor(),
            new Os2SubsetProcessor(),
            new PostSubsetProcessor(),
            new KernSubsetProcessor(),
            new PassThroughTableSubsetProcessor()   // cvt, fpgm, prep, gasp - copied unchanged; only gasp when hinting is removed
        };

        /// <summary>
        /// Creates a new <see cref="OpenTypeFont"/> containing only the necessary data for the specified characters.
        /// </summary>
        public OpenTypeFont CreateSubset(OpenTypeFont originalFont, IEnumerable<int> unicodeChars)
        {
            return CreateSubset(originalFont, unicodeChars, false);
        }

        /// <summary>
        /// Creates a new <see cref="OpenTypeFont"/> containing only the necessary data for the specified characters.
        /// </summary>
        /// <param name="originalFont">The font to subset.</param>
        /// <param name="unicodeChars">The code points the subset must contain.</param>
        /// <param name="removeHinting">True to create an unhinted subset, see <see cref="SubsetOptions.RemoveHinting"/>.</param>
        public OpenTypeFont CreateSubset(OpenTypeFont originalFont, IEnumerable<int> unicodeChars, bool removeHinting)
        {
            return CreateSubset(originalFont, unicodeChars, removeHinting, FontSubsettingContext.DefaultMaxLayoutSubsetWork);
        }

        /// <summary>
        /// Creates a subset, see <see cref="CreateSubset(OpenTypeFont, IEnumerable{int}, bool)"/>, with
        /// the given limit for subsetting GSUB and GPOS, see <see cref="FontSubsettingContext.MaxLayoutSubsetWork"/>.
        /// </summary>
        /// <exception cref="NotSupportedException">
        /// The font has no TrueType outlines (glyf and loca), for example a font with CFF or CFF2
        /// outlines. Only TrueType outlines can be subset.
        /// </exception>
        internal OpenTypeFont CreateSubset(OpenTypeFont originalFont, IEnumerable<int> unicodeChars, bool removeHinting, long maxLayoutSubsetWork)
        {
            if (originalFont == null)
                throw new ArgumentNullException(nameof(originalFont));

            EnsureTrueTypeOutlines(originalFont);

            var context = new FontSubsettingContext(originalFont, unicodeChars);
            context.RemoveHinting = removeHinting;
            context.MaxLayoutSubsetWork = maxLayoutSubsetWork;
            var processors = Processors;

            // Step 1: Discovery Phase - All processors identify required glyphs
            foreach (var processor in processors)
            {
                processor.Discover(context);
            }

            // Step 2: Build Glyph ID Mapping
            BuildGlyphMapping(context);

            // Step 3: Rewrite Phase - Reconstruct tables using the new Glyph IDs
            foreach (var processor in processors)
            {
                processor.Rewrite(context);
            }

            context.SubsetFont.UsedCodePointsForSubset = new List<uint>(context.UsedCodePoints);

            context.SubsetFont.SubsetGlyphMapping = new Dictionary<ushort, ushort>(context.OldToNewGlyphId);

            return context.SubsetFont;
        }

        private static void EnsureTrueTypeOutlines(OpenTypeFont font)
        {
            var tables = font.TableRecords;
            if (tables.ContainsKey(TableNames.Glyf) && tables.ContainsKey(TableNames.Loca))
                return;

            string outlines = tables.ContainsKey(TableNames.Cff2) ? "CFF2"
                : tables.ContainsKey(TableNames.Cff) ? "CFF"
                : null;

            throw new NotSupportedException(outlines != null
                ? string.Format("Font '{0}' has {1} outlines. Only fonts with TrueType outlines (glyf) can be subset.", font.GetEnglishFontFamilyName(), outlines)
                : string.Format("Font '{0}' has no glyf and loca tables. Only fonts with TrueType outlines (glyf) can be subset.", font.GetEnglishFontFamilyName()));
        }

        // Creates a deterministic mapping between old and new Glyph IDs.
        private void BuildGlyphMapping(FontSubsettingContext context)
        {
            // Glyph IDs referenced by GSUB, GPOS or composite glyphs that do not exist in the font
            // cannot be part of the subset. Removing them also keeps the count at most 65535, so every
            // new glyph ID fits in a ushort. Glyph 0 (.notdef) is always kept.
            int numGlyphs = context.OriginalFont.MaxpTable.numGlyphs;
            context.IncludedGlyphs.RemoveWhere(g => g != 0 && g >= numGlyphs);

            var sortedGlyphs = new List<ushort>(context.IncludedGlyphs);
            sortedGlyphs.Sort();

            for (int newId = 0; newId < sortedGlyphs.Count; newId++)
            {
                ushort oldId = sortedGlyphs[newId];
                context.OldToNewGlyphId[oldId] = (ushort)newId;
                context.NewToOldGlyphId.Add(oldId);
            }
        }
    }
}