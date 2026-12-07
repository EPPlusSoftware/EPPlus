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
    internal class SingleSubstHandler : IGsubLookupHandler
    {
        public ushort LookupType => 1;

        public void Discover(FontSubsettingContext context, LookupTable lookup, GsubSubsetProcessor processor)
        {
            // Transitive substitution chains (a -> b -> c) are followed with a work list: every glyph
            // is examined once, and a substitute is examined when it is added. Re-examining every
            // glyph until nothing changes would grow with the square of the chain length.
            var subtables = lookup.SubTables.OfType<SingleSubstSubTable>().ToList();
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
                    ushort substitute = subtable.GetSubstitution(gid);
                    if (substitute != 0 && context.IncludedGlyphs.Add(substitute))
                        pending.Push(substitute);
                }
            }
        }

        public LookupTable Rewrite(FontSubsettingContext context, LookupTable oldLookup)
        {
            var newLookup = new LookupTable { LookupType = 1, LookupFlag = oldLookup.LookupFlag, SubTables = new List<FontTableElement>() };

            foreach (var subtable in oldLookup.SubTables.OfType<SingleSubstSubTable>())
            {
                if (!context.CountSubtableRewrite())
                    break; // Malformed font: see FontSubsettingContext.MaxLayoutSubsetWork.

                var oldMappings = GetMappings(context, subtable);
                var validMappings = new List<GsubRewriteEntry>();

                // Remap to subset glyph IDs, keeping only mappings where both input and output glyphs are included
                foreach (var map in oldMappings)
                {
                    if (context.OldToNewGlyphId.TryGetValue(map.Key, out ushort newInputGid) &&
                        context.OldToNewGlyphId.TryGetValue(map.Value, out ushort newOutputGid))
                    {
                        validMappings.Add(new GsubRewriteEntry { NewInput = newInputGid, NewOutput = newOutputGid });
                    }
                }

                if (validMappings.Count > 0)
                {
                    validMappings.Sort((a, b) => a.NewInput.CompareTo(b.NewInput));
                    var newSub = new SingleSubstSubTableFormat2
                    {
                        SubstituteGlyphIDs = validMappings.Select(m => m.NewOutput).ToArray(),
                        Coverage = CoverageTableFormat2.CreateCoverageFormat2(validMappings.Select(m => m.NewInput).ToList()),
                        GlyphCount = (ushort)validMappings.Count,
                        SubtableFormat = 2
                    };
                    newLookup.SubTables.Add(newSub);
                }
            }
            return newLookup.SubTables.Count > 0 ? newLookup : null;
        }

        /// <summary>
        /// The substitutions of the subtable whose input glyph is in the subset. The subset's glyphs
        /// are examined instead of every glyph the coverage lists, so the cost follows the subset size.
        /// </summary>
        private Dictionary<ushort, ushort> GetMappings(FontSubsettingContext context, SingleSubstSubTable subtable)
        {
            var mappings = new Dictionary<ushort, ushort>();

            foreach (var oldGid in context.NewToOldGlyphId)
            {
                ushort substitutedGid = subtable.GetSubstitution(oldGid);

                if (substitutedGid != 0)
                {
                    mappings[oldGid] = substitutedGid;
                }
            }

            return mappings;
        }
    }
}