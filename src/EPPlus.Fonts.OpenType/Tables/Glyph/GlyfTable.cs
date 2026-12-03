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
  12/03/2026         EPPlus Software AB           Composite glyph closure examines each glyph once
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Loca;
using EPPlus.Fonts.OpenType.Tables.Post;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using static System.Net.Mime.MediaTypeNames;

namespace EPPlus.Fonts.OpenType.Tables.Glyph
{
    /// <summary>
    /// This table contains information that describes the glyphs in the font in the TrueType outline format
    /// https://docs.microsoft.com/en-us/typography/opentype/spec/glyf
    /// </summary>
    public class GlyfTable : FontTableBase
    {
        internal GlyfTable(TableLoaderSettings settings)
        {
            _tableLoaderSettings = settings;
        }

        internal GlyfTable(List<Glyph> glyphs)
        {
            Glyphs = glyphs ?? new List<Glyph>();
        }

        private readonly TableLoaderSettings _tableLoaderSettings;

        public override string Name => TableNames.Glyf;

        public override bool IsEssentialTable => true;

        /// <summary>
        /// All glyphs in the font, indexed by glyph ID.
        /// </summary>
        public List<Glyph> Glyphs { get; set; }

        internal override void SerializeInternal(FontsBinaryWriter writer, FontSerializationContext context)
        {
            if (Glyphs == null || Glyphs.Count == 0)
                return;

            if (_tableLoaderSettings != null)
            {
                // Originalfont: use locaOffsets from loader
                var locaOffsets = TableLoaders.GetLocaTableLoader(_tableLoaderSettings).Load().Offsets;
                for (int i = 0; i < Glyphs.Count; i++)
                {
                    long glyphStart = writer.BaseStream.Position;
                    Glyph glyph = Glyphs[i];

                    if (glyph != null)
                        glyph.Serialize(writer);

                    long glyphEnd = writer.BaseStream.Position;
                    int writtenLength = (int)(glyphEnd - glyphStart);

                    if (i + 1 < locaOffsets.Count)
                    {
                        int expectedLength = (int)(locaOffsets[i + 1] - locaOffsets[i]);
                        if (expectedLength > writtenLength)
                        {
                            int padding = expectedLength - writtenLength;
                            for (int p = 0; p < padding; p++)
                                writer.Write((byte)0);
                        }
                    }
                }
            }
            else
            {
                // Subset-font: align every glyph to 4 bytes
                foreach (var glyph in Glyphs)
                {
                    long start = writer.BaseStream.Position;
                    glyph.Serialize(writer);
                    long end = writer.BaseStream.Position;

                    int writtenLength = (int)(end - start);
                    int padding = (4 - (writtenLength % 4)) % 4;
                    for (int p = 0; p < padding; p++)
                        writer.Write((byte)0);
                }
            }
        }

        internal override void Clear()
        {
            Glyphs.Clear();
        }

        public Glyph GetGlyph(ushort glyphId)
        {
            if (Glyphs == null || glyphId >= Glyphs.Count)
                return null;

            return Glyphs[glyphId];
        }


        /// <summary>
        /// Recursively adds all component glyph IDs used by composite glyphs in the given set.
        /// Uses GetGlyph() to ensure lazy-loaded glyphs are properly resolved.
        /// Critical for correct subsetting of fonts with composite glyphs (å, ä, ö, ﬁ, ﬂ, etc.).
        /// </summary>
        /// <param name="glyphSet">Set of glyph IDs to expand with component dependencies</param>
        public void ResolveCompositeGlyphs(HashSet<ushort> glyphSet)
        {
            ResolveCompositeGlyphsCountingExamined(glyphSet);
        }

        /// <summary>
        /// Adds the components of the composite glyphs in <paramref name="glyphSet"/>, and their
        /// components in turn, and returns the number of glyphs examined. Every glyph is examined
        /// once: only glyphs that were just added are examined again, so a long chain of composite
        /// glyphs costs time in proportion to its length instead of its square.
        /// </summary>
        internal int ResolveCompositeGlyphsCountingExamined(HashSet<ushort> glyphSet)
        {
            if (glyphSet == null) throw new ArgumentNullException("glyphSet");

            var pending = new Stack<ushort>(glyphSet);
            int examined = 0;
            while (pending.Count > 0)
            {
                examined++;
                Glyph glyph = this.GetGlyph(pending.Pop());
                if (glyph == null || glyph.Header.numberOfContours >= 0 || glyph.CompositeData == null)
                    continue;

                foreach (GlyphComponent component in glyph.CompositeData.Components)
                {
                    if (glyphSet.Add(component.GlyphIndex))
                        pending.Push(component.GlyphIndex);
                }
            }
            return examined;
        }

        public string GetGlyphName(ushort glyphId, OpenTypeFont font)
        {
            // 1. Försök hämta från 'post' table (Format 2.0 – namnarray)
            if (font.PostTable is PostTable post && post.version.Major == 2 && post.version.Minor == 0 && post.glyphNameIndex != null)
            {
                if (glyphId < post.glyphNameIndex.Count)
                {
                    ushort nameIndex = post.glyphNameIndex[glyphId];

                    // nameIndex 0–257 = standard Macintosh names
                    if (nameIndex <= 257)
                    {
                        return StandardMacGlyphNames.NameFromIndex(nameIndex);
                    }

                    // nameIndex > 257 = custom name in string data
                    if (nameIndex - 258 < post.glyphNameIndex?.Count)
                    {
                        return post.glyphNames[nameIndex - 258];
                    }
                }
            }

            // 3. Sista utvägen: returnera "gidXXXXX"
            return $"gid{glyphId}";
        }
    }
}
