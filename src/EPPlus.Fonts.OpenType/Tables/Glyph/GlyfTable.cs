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
  12/04/2026         EPPlus Software AB           Glyphs are read one at a time on first access
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Glyph.Serialization;
using EPPlus.Fonts.OpenType.Tables.Post;
using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Threading;

namespace EPPlus.Fonts.OpenType.Tables.Glyph
{
    /// <summary>
    /// This table contains information that describes the glyphs in the font in the TrueType outline format
    /// https://docs.microsoft.com/en-us/typography/opentype/spec/glyf
    /// </summary>
    /// <remarks>
    /// For a font read from data, each glyph is parsed the first time it is accessed and then kept.
    /// Measuring and subsetting only touch the glyphs they use, so a large font (for example a CJK
    /// font with tens of thousands of glyphs) is never parsed in full unless all glyphs are enumerated.
    /// The table is safe to read from several threads: each first-time read uses its own reader over
    /// the immutable font data, and the parsed glyph is published atomically, so all callers get the
    /// same instance.
    /// </remarks>
    public class GlyfTable : FontTableBase
    {
        /// <summary>Stored in a slot whose glyph was read and is empty or malformed, so it is not read again.</summary>
        private static readonly object NoGlyph = new object();

        // Font read from data: glyphs are read on first access.
        private readonly FontTableReaderFactory _readerFactory;
        private readonly long _glyfOffset;
        private readonly uint _glyfLength;
        private readonly uint[] _locaOffsets;
        private readonly object[] _slots;
        private int _parsedGlyphCount;

        // Table built in memory (e.g. a subset): glyphs are given as a list.
        private readonly List<Glyph> _glyphList;

        private readonly GlyphCollection _glyphs;

        /// <summary>
        /// Creates a table that reads glyphs from the font data on first access.
        /// </summary>
        /// <param name="readerFactory">Creates readers over the font data.</param>
        /// <param name="glyfOffset">Offset of the glyf table in the font data.</param>
        /// <param name="glyfLength">Length of the glyf table according to the table directory.</param>
        /// <param name="locaOffsets">The loca offsets, one more than the number of glyphs.</param>
        internal GlyfTable(FontTableReaderFactory readerFactory, uint glyfOffset, uint glyfLength, uint[] locaOffsets)
        {
            _readerFactory = readerFactory ?? throw new ArgumentNullException(nameof(readerFactory));
            _glyfOffset = glyfOffset;
            _glyfLength = glyfLength;
            _locaOffsets = locaOffsets ?? new uint[0];
            _slots = new object[_locaOffsets.Length > 0 ? _locaOffsets.Length - 1 : 0];
            _glyphs = new GlyphCollection(this);
        }

        internal GlyfTable(List<Glyph> glyphs)
        {
            _glyphList = glyphs ?? new List<Glyph>();
            _glyphs = new GlyphCollection(this);
        }

        public override string Name => TableNames.Glyf;

        public override bool IsEssentialTable => true;

        /// <summary>
        /// All glyphs in the font, indexed by glyph ID. An empty glyph (for example a space) is null.
        /// For a font read from data, glyphs are parsed as they are accessed: enumerating the whole
        /// list parses every glyph, so use <see cref="GetGlyph(ushort)"/> when only some are needed.
        /// </summary>
        public IReadOnlyList<Glyph> Glyphs => _glyphs;

        private bool ReadsFromFontData => _slots != null;

        private int GlyphCount => ReadsFromFontData ? _slots.Length : _glyphList.Count;

        /// <summary>Number of glyphs parsed from the font data so far (for tests and diagnostics).</summary>
        internal int ParsedGlyphCount => Volatile.Read(ref _parsedGlyphCount);

        /// <summary>
        /// Returns the glyph with the given ID, or null if the glyph is empty, malformed or out of range.
        /// </summary>
        public Glyph GetGlyph(ushort glyphId)
        {
            if (glyphId >= GlyphCount)
                return null;

            return GetGlyphAt(glyphId, null);
        }

        /// <param name="index">A valid glyph index.</param>
        /// <param name="sharedReader">A reader to parse with, or null to create one for this call.
        /// A shared reader must only be used by one thread.</param>
        private Glyph GetGlyphAt(int index, FontsBinaryReader sharedReader)
        {
            if (!ReadsFromFontData)
                return _glyphList[index];

            object slot = Volatile.Read(ref _slots[index]);
            if (slot == null)
            {
                object parsed = (object)ReadGlyph(index, sharedReader) ?? NoGlyph;
                // If another thread stored the glyph first, use its instance.
                slot = Interlocked.CompareExchange(ref _slots[index], parsed, null) ?? parsed;
            }
            return slot as Glyph;
        }

        private Glyph ReadGlyph(int index, FontsBinaryReader sharedReader)
        {
            uint start = _locaOffsets[index];
            uint end = _locaOffsets[index + 1];

            if (start == end)
                return null;

            // Spec: loca offsets must be ascending and point inside the glyf table.
            // A malformed entry is treated as an empty glyph.
            if (end < start || end > _glyfLength)
                return null;

            Interlocked.Increment(ref _parsedGlyphCount);

            FontsBinaryReader reader = sharedReader ?? _readerFactory.CreateReader();
            try
            {
                reader.BaseStream.Position = _glyfOffset + start;
                return GlyphDeserializer.Deserialize(reader, _glyfOffset + end);
            }
            catch (InvalidDataException)
            {
                // The glyph data does not fit within its loca range - treat as empty glyph.
                return null;
            }
            finally
            {
                if (sharedReader == null)
                    reader.Dispose();
            }
        }

        internal override void SerializeInternal(FontsBinaryWriter writer, FontSerializationContext context)
        {
            int count = GlyphCount;
            if (count == 0)
                return;

            if (ReadsFromFontData)
            {
                // Font read from data: keep the original glyph positions by padding each glyph to its loca length.
                using (var reader = _readerFactory.CreateReader())
                {
                    for (int i = 0; i < count; i++)
                    {
                        long glyphStart = writer.BaseStream.Position;
                        Glyph glyph = GetGlyphAt(i, reader);

                        if (glyph != null)
                            glyph.Serialize(writer);

                        int writtenLength = (int)(writer.BaseStream.Position - glyphStart);
                        int expectedLength = (int)(_locaOffsets[i + 1] - _locaOffsets[i]);
                        for (int p = writtenLength; p < expectedLength; p++)
                            writer.Write((byte)0);
                    }
                }
            }
            else
            {
                // Subset-font: align every glyph to 4 bytes
                foreach (var glyph in _glyphList)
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
            if (ReadsFromFontData)
            {
                // The glyphs can be read again from the font data, so this only releases parsed glyphs.
                for (int i = 0; i < _slots.Length; i++)
                    Volatile.Write(ref _slots[i], null);
            }
            else
            {
                _glyphList.Clear();
            }
        }

        /// <summary>
        /// Read-only view of the glyphs. Reading an element parses that glyph if needed; enumerating
        /// parses the glyphs in order with one reader.
        /// </summary>
        private sealed class GlyphCollection : IReadOnlyList<Glyph>
        {
            private readonly GlyfTable _table;

            internal GlyphCollection(GlyfTable table)
            {
                _table = table;
            }

            public int Count => _table.GlyphCount;

            public Glyph this[int index]
            {
                get
                {
                    if (index < 0 || index >= _table.GlyphCount)
                        throw new ArgumentOutOfRangeException(nameof(index));
                    return _table.GetGlyphAt(index, null);
                }
            }

            public IEnumerator<Glyph> GetEnumerator()
            {
                if (!_table.ReadsFromFontData)
                {
                    foreach (Glyph glyph in _table._glyphList)
                        yield return glyph;
                    yield break;
                }

                using (var reader = _table._readerFactory.CreateReader())
                {
                    for (int i = 0; i < _table._slots.Length; i++)
                        yield return _table.GetGlyphAt(i, reader);
                }
            }

            IEnumerator IEnumerable.GetEnumerator()
            {
                return GetEnumerator();
            }
        }

        /// <summary>
        /// Recursively adds all component glyph IDs used by composite glyphs in the given set.
        /// Uses GetGlyph(), so only the glyphs in the set and their components are parsed.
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
