using EPPlus.Fonts.OpenType.Subsetting;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Coverage;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Lookups;
using EPPlus.Fonts.OpenType.Tables.Gsub.Data.Lookups;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace EPPlus.Fonts.OpenType.Tables.Gsub.Handlers
{
    internal class ChainingContextualHandler : IGsubLookupHandler
    {
        public ushort LookupType => 6;

        public void Discover(FontSubsettingContext context, LookupTable lookup, GsubSubsetProcessor processor)
        {
            // Intentionally empty. A chaining contextual lookup substitutes nothing itself; it only
            // invokes other lookups. GsubSubsetProcessor.Discover runs every lookup in the font in a
            // fixpoint loop, so the referenced lookups are discovered there anyway. Discovering them
            // recursively from here added nothing to the result, and with a lookup that references
            // itself (directly or through an extension lookup) it recursed until the process crashed
            // with a stack overflow.
        }

        public LookupTable Rewrite(FontSubsettingContext context, LookupTable oldLookup)
        {
            var newLookup = new LookupTable
            {
                LookupType = 6,
                LookupFlag = oldLookup.LookupFlag,
                SubTables = new List<FontTableElement>()
            };

            foreach (var subtable in oldLookup.SubTables.OfType<ChainingContextualSubstFormat3>())
            {
                var rewritten = subtable.Rewrite(context);

                if (rewritten != null)
                {
                    newLookup.SubTables.Add(rewritten);
                }
            }

            if (newLookup.SubTables.Count > 0)
            {
                return newLookup;
            }

            return null;
        }
    }
}