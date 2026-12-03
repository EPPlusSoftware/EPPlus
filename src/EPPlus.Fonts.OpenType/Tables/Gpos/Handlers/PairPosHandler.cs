/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  01/12/2026         EPPlus Software AB           GPOS Type 2 (PairPos) handler
  09/07/2026         EPPlus Software AB           Sort expanded pair records by second glyph
  12/03/2026         EPPlus Software AB           Rewrite from the subset's glyphs, with a work limit
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Subsetting;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.ClassDef;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Coverage;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Lookups;
using EPPlus.Fonts.OpenType.Tables.Gpos.Data.Lookups;
using EPPlus.Fonts.OpenType.Tables.Gpos.Data.Lookups.LookupType2;
using System.Collections.Generic;

namespace EPPlus.Fonts.OpenType.Tables.Gpos.Handlers
{
    /// <summary>
    /// Handler for GPOS Lookup Type 2: Pair Adjustment Positioning (Kerning).
    /// Subsets PairPos lookups by filtering glyph pairs and remapping IDs.
    /// </summary>
    internal class PairPosHandler : IGposLookupHandler
    {
        private class GlyphMapping
        {
            public ushort OldGlyphId { get; set; }
            public ushort NewGlyphId { get; set; }
            public int OldCoverageIndex { get; set; }
        }

        public ushort LookupType => 2;

        /// <summary>
        /// Phase 1: Discover.
        /// PairPos doesn't add new glyphs - it only positions existing pairs.
        /// </summary>
        public void Discover(FontSubsettingContext context, LookupTable lookup, GposSubsetProcessor processor)
        {
            // No-op: positioning doesn't require additional glyphs
        }

        /// <summary>
        /// Phase 2: Rewrite the lookup with subsetted data and remapped glyph IDs.
        /// </summary>
        public LookupTable Rewrite(FontSubsettingContext context, LookupTable lookup)
        {
            var newLookup = new LookupTable
            {
                LookupType = lookup.LookupType,
                LookupFlag = lookup.LookupFlag,
                MarkFilteringSet = lookup.MarkFilteringSet,
                SubTables = new List<FontTableElement>()
            };

            foreach (var subtable in lookup.SubTables)
            {
                if (!context.CountSubtableRewrite())
                    break; // Malformed font: see FontSubsettingContext.MaxLayoutSubsetWork.

                GposSubTableBase rewritten = null;

                if (subtable is PairPosSubTableFormat1 format1)
                {
                    rewritten = RewriteFormat1(context, format1);
                }
                else if (subtable is PairPosSubTableFormat2 format2) // ← Aktivera!
                {
                    rewritten = RewriteFormat2(context, format2);
                }

                if (rewritten != null)
                {
                    newLookup.SubTables.Add(rewritten);
                }
            }

            return newLookup.SubTables.Count > 0 ? newLookup : null;
        }

        /// <summary>
        /// Rewrites a PairPos Format 1 subtable.
        /// </summary>
        private PairPosSubTableFormat1 RewriteFormat1(FontSubsettingContext context, PairPosSubTableFormat1 original)
        {
            // Build list of included first glyphs with their coverage indices
            var includedGlyphs = new List<GlyphMapping>();

            // The subset's glyphs in ascending original glyph ID order, so the cost follows the
            // subset size instead of the 65535 possible glyph IDs.
            foreach (ushort oldGlyphId in context.NewToOldGlyphId)
            {
                int coverageIndex = original.Coverage.GetGlyphIndex(oldGlyphId);
                if (coverageIndex >= 0 && coverageIndex < original.PairSets.Count)
                {
                    if (context.OldToNewGlyphId.TryGetValue(oldGlyphId, out ushort newGlyphId))
                    {
                        includedGlyphs.Add(new GlyphMapping
                        {
                            OldGlyphId = oldGlyphId,
                            NewGlyphId = newGlyphId,
                            OldCoverageIndex = coverageIndex
                        });
                    }
                }
            }

            if (includedGlyphs.Count == 0)
                return null;

            // Sort by NEW glyph ID (for coverage)
            includedGlyphs.Sort((a, b) => a.NewGlyphId.CompareTo(b.NewGlyphId));

            // Build PairSets in new coverage order
            var newPairSets = new List<PairSet>();
            var newGlyphIds = new List<ushort>();

            foreach (var mapping in includedGlyphs)
            {
                var oldPairSet = original.PairSets[mapping.OldCoverageIndex];
                if (oldPairSet != null)
                {
                    var newPairSet = FilterPairSet(context, oldPairSet);

                    if (newPairSet != null && newPairSet.PairValueRecords.Count > 0)
                    {
                        newGlyphIds.Add(mapping.NewGlyphId);
                        newPairSets.Add(newPairSet);
                    }
                }
            }

            if (newPairSets.Count == 0)
                return null;

            // Create new coverage with sorted glyph IDs
            var newCoverage = new CoverageTableFormat1
            {
                CoverageFormat = 1,
                GlyphCount = (ushort)newGlyphIds.Count,
                GlyphArray = newGlyphIds.ToArray()
            };

            var rewritten = new PairPosSubTableFormat1
            {
                SubtableFormat = 1,
                ValueFormat1 = original.ValueFormat1,
                ValueFormat2 = original.ValueFormat2,
                Coverage = newCoverage,
                PairSets = newPairSets
            };

            return rewritten;
        }

        /// <summary>
        /// Rewrites a PairPos Format 2 subtable as Format 2. The coverage and both class definitions
        /// are remapped to the subset's glyph IDs, and only the classes used by subset glyphs are kept
        /// (renumbered in ascending order; class 0 stays 0). Every remaining glyph pair resolves to the
        /// same value as in the original font. Work and output size grow with the subset size and the
        /// number of used classes. Expanding every class pair to individual glyph pairs (Format 1), as
        /// was done before, grew with the subset size squared and could overflow the 16-bit offsets of
        /// a Format 1 subtable.
        /// </summary>
        private PairPosSubTableFormat2 RewriteFormat2(FontSubsettingContext context, PairPosSubTableFormat2 original)
        {
            if (original.Coverage == null || original.ClassMatrix == null)
                return null;

            var firstGlyphs = new List<ushort>();
            var firstGlyphClasses = new List<KeyValuePair<ushort, int>>();   // new glyph ID, original class
            var secondGlyphClasses = new List<KeyValuePair<ushort, int>>();  // new glyph ID, original class

            // NewToOldGlyphId is in ascending order of both old and new glyph IDs, so the lists stay sorted.
            foreach (ushort oldId in context.NewToOldGlyphId)
            {
                ushort newId = context.OldToNewGlyphId[oldId];

                int class2 = original.ClassDef2?.GetClass(oldId) ?? 0;
                if (class2 > 0 && class2 < original.Class2Count)
                    secondGlyphClasses.Add(new KeyValuePair<ushort, int>(newId, class2));

                if (original.Coverage.GetGlyphIndex(oldId) < 0)
                    continue;

                int class1 = original.ClassDef1?.GetClass(oldId) ?? 0;
                if (class1 < 0 || class1 >= original.Class1Count)
                    continue; // Invalid class: leave the glyph out, as before.

                firstGlyphs.Add(newId);
                if (class1 > 0)
                    firstGlyphClasses.Add(new KeyValuePair<ushort, int>(newId, class1));
            }

            if (firstGlyphs.Count == 0)
                return null;

            Dictionary<int, ushort> class1Map = BuildClassMap(firstGlyphClasses);
            Dictionary<int, ushort> class2Map = BuildClassMap(secondGlyphClasses);

            // Device tables are not carried over: their offsets point into the original subtable.
            ushort valueFormat1 = (ushort)(original.ValueFormat1 & 0x000F);
            ushort valueFormat2 = (ushort)(original.ValueFormat2 & 0x000F);

            // The matrix follows the 16-byte header and every offset in the subtable is 16-bit.
            long matrixBytes = (long)class1Map.Count * class2Map.Count
                               * (ValueRecord.GetSize(valueFormat1) + ValueRecord.GetSize(valueFormat2));
            if (16 + matrixBytes > ushort.MaxValue)
                return null;

            var matrix = new PairValueRecord[class1Map.Count, class2Map.Count];
            foreach (var c1 in class1Map)
            {
                foreach (var c2 in class2Map)
                {
                    matrix[c1.Value, c2.Value] = original.ClassMatrix[c1.Key, c2.Key];
                }
            }

            return new PairPosSubTableFormat2
            {
                SubtableFormat = 2,
                ValueFormat1 = valueFormat1,
                ValueFormat2 = valueFormat2,
                Coverage = CoverageTableFormat2.CreateCoverageFormat2(firstGlyphs),
                ClassDef1 = CreateClassDef(firstGlyphClasses, class1Map),
                ClassDef2 = CreateClassDef(secondGlyphClasses, class2Map),
                Class1Count = (ushort)class1Map.Count,
                Class2Count = (ushort)class2Map.Count,
                ClassMatrix = matrix
            };
        }

        /// <summary>
        /// Maps each class used by the subset to a new class number: class 0 (glyphs not listed in the
        /// class definition) stays 0, the other used classes get 1, 2, 3... in ascending order.
        /// </summary>
        private static Dictionary<int, ushort> BuildClassMap(List<KeyValuePair<ushort, int>> glyphClasses)
        {
            var used = new SortedSet<int> { 0 };
            foreach (var glyphClass in glyphClasses)
                used.Add(glyphClass.Value);

            var map = new Dictionary<int, ushort>();
            foreach (int oldClass in used)
                map[oldClass] = (ushort)map.Count;
            return map;
        }

        /// <summary>
        /// Builds a ClassDef format 2 from glyph/class pairs sorted by glyph ID, with classes renumbered
        /// through <paramref name="classMap"/>. Consecutive glyphs with the same class share one range.
        /// Glyphs that are not listed get class 0.
        /// </summary>
        private static ClassDefFormat2 CreateClassDef(List<KeyValuePair<ushort, int>> glyphClasses, Dictionary<int, ushort> classMap)
        {
            var ranges = new List<ClassRangeRecord>();
            ClassRangeRecord current = null;
            foreach (var glyphClass in glyphClasses)
            {
                ushort newClass = classMap[glyphClass.Value];
                if (current != null && current.Class == newClass && current.EndGlyphID + 1 == glyphClass.Key)
                {
                    current.EndGlyphID = glyphClass.Key;
                }
                else
                {
                    current = new ClassRangeRecord
                    {
                        StartGlyphID = glyphClass.Key,
                        EndGlyphID = glyphClass.Key,
                        Class = newClass
                    };
                    ranges.Add(current);
                }
            }
            return new ClassDefFormat2 { ClassRangeRecords = ranges };
        }

        /// <summary>
        /// Filters a PairSet to only include pairs where second glyph is in subset.
        /// Remaps second glyph IDs.
        /// <para>
        /// No re-sorting is needed here. The input is ordered by original glyph id, and
        /// SubsetFontBuilder.BuildGlyphMapping assigns new ids in ascending order of the old
        /// ones, so the remapping is monotonic and preserves the ordering the binary search in
        /// PairPosSubTableFormat1.TryGetPairAdjustment depends on.
        /// </para>
        /// </summary>
        private PairSet FilterPairSet(FontSubsettingContext context, PairSet original)
        {
            var newRecords = new List<PairValueRecord>();

            foreach (var record in original.PairValueRecords)
            {
                // Check if second glyph is included in subset
                if (context.OldToNewGlyphId.TryGetValue(record.SecondGlyph, out ushort newSecondGlyph))
                {
                    var newRecord = new PairValueRecord
                    {
                        SecondGlyph = newSecondGlyph, // Remapped ID
                        Value1 = record.Value1,
                        Value2 = record.Value2
                    };
                    newRecords.Add(newRecord);
                }
            }

            if (newRecords.Count == 0)
                return null;

            return new PairSet
            {
                PairValueRecords = newRecords
            };
        }
    }
}