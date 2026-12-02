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
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Cmap.Mappings;
using EPPlus.Fonts.OpenType.Tables.Cmap.Serialization;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace EPPlus.Fonts.OpenType.Tables.Cmap
{
    internal class CmapSubtable12 : CmapSubtableBase
    {
        public override ushort Format { get; } = 12;

        public override uint Length { get; internal set; }

        public override uint Language { get; internal set; }

        public ushort Reserved { get; } = 0;

        public uint NumGroups { get; internal set; }

        public List<SequencialMapGroup> Groups { get; } = new List<SequencialMapGroup>();

        // Highest valid Unicode code point. Format 12 allows uint, but anything above this is invalid.
        private const uint MaxUnicodeCodePoint = 0x10FFFF;

        public override GlyphMappings GetGlyphMappings()
        {
            var mapping = new GlyphMappings();

            // Spec: groups must be sorted and must not overlap. We enforce this by never mapping
            // a code point already covered by a previous group. This caps the total number of
            // iterations at 0x110000, regardless of what the font file contains.
            long nextAllowed = 0;

            foreach (var group in Groups)
            {
                uint startCharCode = group.StartCharCode;
                uint endCharCode = group.EndCharCode;
                uint startGlyphId = group.StartGlyphId;

                if (endCharCode < startCharCode) continue;          // invalid group
                if (startCharCode > MaxUnicodeCodePoint) continue;  // entirely outside Unicode

                long from = Math.Max((long)startCharCode, nextAllowed);
                long to = Math.Min((long)endCharCode, MaxUnicodeCodePoint);

                // long loop variable so it cannot wrap around like a uint would
                for (long charCode = from; charCode <= to; charCode++)
                {
                    ushort glyphIndex = (ushort)(startGlyphId + (uint)(charCode - startCharCode));
                    mapping.AddMapping((uint)charCode, glyphIndex);
                }

                if (to + 1 > nextAllowed) nextAllowed = to + 1;
            }

            return mapping;
        }


        internal override int MapCodePointToGlyph(int codePoint)
        {
            int left = 0;
            int right = Groups.Count - 1;

            while (left <= right)
            {
                int mid = (left + right) / 2;
                var group = Groups[mid];

                if (codePoint < group.StartCharCode)
                    right = mid - 1;
                else if (codePoint > group.EndCharCode)
                    left = mid + 1;
                else
                    return (int)(group.StartGlyphId + (codePoint - group.StartCharCode));
            }

            return -1;
        }


        public override bool TryGetGlyphId(uint codePoint, out ushort glyphId)
        {
            glyphId = 0;

            // Performance optimization: Use binary search
            // Groups are sorted by StartCharCode per OpenType spec

            if (Groups == null || Groups.Count == 0)
                return false;

            int left = 0;
            int right = Groups.Count - 1;

            while (left <= right)
            {
                int mid = left + (right - left) / 2;
                var group = Groups[mid];

                if (codePoint < group.StartCharCode)
                {
                    // Code point is before this group
                    right = mid - 1;
                }
                else if (codePoint > group.EndCharCode)
                {
                    // Code point is after this group
                    left = mid + 1;
                }
                else
                {
                    // Code point is within this group's range
                    uint offset = codePoint - group.StartCharCode;
                    glyphId = (ushort)(group.StartGlyphId + offset);
                    return glyphId != 0;
                }
            }

            // Not found in any group
            return false;
        }

        internal override void Serialize(FontsBinaryWriter writer)
        {
            var serializer = new CmapSubtable12Serializer();
            serializer.Serialize(this, writer);
        }
    }
}
