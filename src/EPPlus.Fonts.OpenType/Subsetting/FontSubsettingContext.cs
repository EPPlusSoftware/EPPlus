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
  12/03/2026         EPPlus Software AB           Limit for the work of subsetting GSUB and GPOS
 *************************************************************************************************/
using System;
using System.Collections.Generic;

namespace EPPlus.Fonts.OpenType.Subsetting
{
    /// <summary>
    /// Shared context object passed through the subsetting pipeline.
    /// Holds all mutable state needed by processors.
    /// .NET 3.5 compatible.
    /// </summary>
    public class FontSubsettingContext
    {
        // Immutable – set once in constructor
        public OpenTypeFont OriginalFont { get; private set; }
        public OpenTypeFont SubsetFont { get; private set; }

        // Mutable collections – processors fill these
        public HashSet<uint> UsedCodePoints { get; private set; }
        public HashSet<ushort> IncludedGlyphs { get; private set; }
        public Dictionary<ushort, ushort> OldToNewGlyphId { get; private set; }
        public List<ushort> NewToOldGlyphId { get; private set; }

        internal GsubSubsetProcessor GsubProcessor { get; set; }

        public Dictionary<ushort, ushort> GlyphIdMap { get; } = new Dictionary<ushort, ushort>();
        internal GposSubsetProcessor GposProcessor { get; set; }

        /// <summary>
        /// True when the subset is created without TrueType hinting, see <see cref="SubsetOptions.RemoveHinting"/>.
        /// Read by the processors that write glyf, maxp, head and the hinting tables.
        /// </summary>
        internal bool RemoveHinting { get; set; }

        /// <summary>
        /// Default for <see cref="MaxLayoutSubsetWork"/>.
        /// About 12 times the most measured for real fonts: 21.5 million for Gabriola subset with
        /// all its glyphs, 11.5 million for SansSerifCollection (measured on 560 font faces). A unit
        /// takes about 20-60 ns, so a malformed font is stopped after some seconds.
        /// </summary>
        internal const long DefaultMaxLayoutSubsetWork = 256000000;

        /// <summary>
        /// Maximum work for subsetting the layout tables (GSUB and GPOS): every glyph, ligature or
        /// lookup examined when finding the glyphs GSUB and GPOS add, and every glyph examined when a
        /// subtable is rewritten for the subset, counts as one. A malformed font can chain
        /// substitutions across many lookups so that every pass over the lookups adds a single glyph,
        /// or reference the same subtable many times so it is rewritten many times, which makes the
        /// work grow with the square of the table size or worse. When the limit is reached the search
        /// stops and the remaining subtables are left out; the subset is still a valid font but can
        /// lack substitutions or positioning.
        /// </summary>
        internal long MaxLayoutSubsetWork { get; set; } = DefaultMaxLayoutSubsetWork;

        /// <summary>
        /// The work counted so far, see <see cref="MaxLayoutSubsetWork"/>.
        /// </summary>
        internal long LayoutSubsetWork { get; private set; }

        /// <summary>
        /// True when the work has reached <see cref="MaxLayoutSubsetWork"/>.
        /// </summary>
        internal bool LayoutSubsetWorkExceeded
        {
            get { return LayoutSubsetWork >= MaxLayoutSubsetWork; }
        }

        /// <summary>
        /// Counts <paramref name="amount"/> units of layout subsetting work. Returns false when the
        /// limit has been reached and the work should stop.
        /// </summary>
        internal bool CountLayoutSubsetWork(int amount)
        {
            LayoutSubsetWork += amount;
            return LayoutSubsetWork < MaxLayoutSubsetWork;
        }

        /// <summary>
        /// Counts the work of rewriting one subtable, which examines every glyph of the subset once.
        /// Returns false when the limit has been reached and the subtable should be left out.
        /// </summary>
        internal bool CountSubtableRewrite()
        {
            return CountLayoutSubsetWork(Math.Max(1, NewToOldGlyphId.Count));
        }

        /// <summary>
        /// Creates a new subsetting context and initializes all collections.
        /// </summary>
        public FontSubsettingContext(OpenTypeFont originalFont, IEnumerable<int> unicodeChars)
        {
            if (originalFont == null) throw new ArgumentNullException("originalFont");

            OriginalFont = originalFont;
            SubsetFont = new OpenTypeFont(originalFont.Format, true);

            SubsetFont.AddOrReplaceTable(originalFont.HeadTable.Clone());
            if (originalFont.NameTable != null)
                SubsetFont.AddOrReplaceTable(originalFont.NameTable.Clone());


            UsedCodePoints = new HashSet<uint>();
            IncludedGlyphs = new HashSet<ushort>();
            OldToNewGlyphId = new Dictionary<ushort, ushort>();
            NewToOldGlyphId = new List<ushort>();

            // Fill UsedCodePoints (including space)
            foreach (int c in unicodeChars)
            {
                uint cp = (uint)c;
                if (cp <= 0x10FFFF)
                    UsedCodePoints.Add(cp);
            }

            // Always include space (code point 32)
            UsedCodePoints.Add(32);
        }
    }
}
