/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  09/09/2026         EPPlus Software AB           GSUB Multiple Substitution (Type 2) support
  12/03/2026         EPPlus Software AB           Glyph closure and rewrite: work list, subset-sized loops, work limit
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Subsetting;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Coverage;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Lookups;
using EPPlus.Fonts.OpenType.Tables.Gsub.Data.Lookups;
using System.Collections.Generic;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tables.Gsub.Handlers
{
    /// <summary>
    /// Subsetting handler for GSUB Lookup Type 2 (Multiple Substitution). Unlike Lookup Type 1
    /// (single glyph output) this substitutes ONE input glyph for a SEQUENCE of output glyphs -
    /// every glyph in that sequence is a new reference beyond what the ordinary cmap lookup for
    /// the source text would find, so it must be discovered here the same way a variation
    /// sequence's variant glyph or a ligature's result glyph is.
    /// </summary>
    internal class MultipleSubstHandler : IGsubLookupHandler
    {
        public ushort LookupType => 2;

        public void Discover(FontSubsettingContext context, LookupTable lookup, GsubSubsetProcessor processor)
        {
            // A substituted glyph can itself be substituted (transitive chains). Followed with a work
            // list, as in SingleSubstHandler: every glyph is examined once, and a glyph of a sequence
            // is examined when it is added.
            var subtables = lookup.SubTables.OfType<MultipleSubstSubTable>().ToList();
            if (subtables.Count == 0)
                return;

            var pending = new Stack<ushort>(context.IncludedGlyphs);
            while (pending.Count > 0)
            {
                if (!context.CountLayoutSubsetWork(subtables.Count))
                    return; // Malformed font: see FontSubsettingContext.MaxLayoutSubsetWork.

                ushort gid = pending.Pop();
                foreach (var subtable in subtables)
                {
                    ushort[] sequence = subtable.GetSubstitution(gid);
                    if (sequence == null) continue;

                    if (!context.CountLayoutSubsetWork(sequence.Length))
                        return;
                    foreach (ushort outGid in sequence)
                    {
                        if (context.IncludedGlyphs.Add(outGid))
                            pending.Push(outGid);
                    }
                }
            }
        }

        public LookupTable Rewrite(FontSubsettingContext context, LookupTable oldLookup)
        {
            var newLookup = new LookupTable
            {
                LookupType = 2,
                LookupFlag = oldLookup.LookupFlag,
                SubTables = new List<FontTableElement>()
            };

            foreach (var oldSubtable in oldLookup.SubTables.OfType<MultipleSubstSubTable>())
            {
                if (!context.CountSubtableRewrite())
                    break; // Malformed font: see FontSubsettingContext.MaxLayoutSubsetWork.
                if (oldSubtable.Coverage == null) continue;

                var newInputs = new List<ushort>();
                var newSequences = new List<ushort[]>();

                // 1. Only triggering glyphs that are part of the subset: the subset's glyphs are
                // examined instead of every glyph the coverage lists, so the cost follows the subset size.
                foreach (ushort oldInputGid in context.NewToOldGlyphId)
                {
                    ushort newInputGid = context.OldToNewGlyphId[oldInputGid];

                    ushort[] oldSequence = oldSubtable.GetSubstitution(oldInputGid);
                    if (oldSequence == null) continue;

                    // 2. Every glyph in the output sequence must also be in the subset - if even
                    // one is missing, the whole substitution is invalid and must be dropped,
                    // rather than emitting a sequence with a dangling .notdef in the middle.
                    var newSequence = new ushort[oldSequence.Length];
                    bool allMapped = true;

                    for (int i = 0; i < oldSequence.Length; i++)
                    {
                        if (!context.OldToNewGlyphId.TryGetValue(oldSequence[i], out ushort newOutGid))
                        {
                            allMapped = false;
                            break;
                        }
                        newSequence[i] = newOutGid;
                    }

                    if (!allMapped) continue;

                    newInputs.Add(newInputGid);
                    newSequences.Add(newSequence);
                }

                if (newInputs.Count == 0) continue;

                // Coverage requires strictly sorted glyph IDs - keep Sequences in the same
                // relative order as the (now sorted) inputs.
                var order = Enumerable.Range(0, newInputs.Count).OrderBy(i => newInputs[i]).ToArray();
                var sortedInputs = order.Select(i => newInputs[i]).ToList();
                var sortedSequences = order.Select(i => newSequences[i]).ToList();

                var newSubtable = new MultipleSubstSubTable
                {
                    SubtableFormat = 1,
                    Coverage = CoverageTableFormat2.CreateCoverageFormat2(sortedInputs),
                    Sequences = sortedSequences
                };
                newLookup.SubTables.Add(newSubtable);
            }

            return newLookup.SubTables.Count > 0 ? newLookup : null;
        }
    }
}