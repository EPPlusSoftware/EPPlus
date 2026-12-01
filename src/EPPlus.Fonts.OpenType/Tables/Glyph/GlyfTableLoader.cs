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


using EPPlus.Fonts.OpenType.Tables.Glyph.Serialization;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tables.Glyph
{
    internal class GlyfTableLoader : TableLoader<GlyfTable>
    {
        private readonly uint[] _glyphOffsets;
        private readonly BoundingRectangle _emptyGlyph;

        public GlyfTableLoader(TableLoaderSettings settings) : base(settings, TableNames.Glyf)
        {
            _glyphOffsets = TableLoaders.GetLocaTableLoader(settings).Load().Offsets.ToArray();
            _emptyGlyph = TableLoaders.GetHeadTableLoader(settings).Load().GetDefaultBounds();
            _settings = settings;
        }


        private readonly TableLoaderSettings _settings;

        protected override GlyfTable LoadInternal()
        {
            var glyphs = new Glyph[_glyphOffsets.Length];
            _reader.SetContext("glyf");
            for (int i = 0; i < _glyphOffsets.Length - 1; i++)
            {
                var start = _glyphOffsets[i];
                var end = _glyphOffsets[i + 1];

                if (start == end)
                {
                    continue;
                }

                // Spec: loca offsets must be ascending and point inside the glyf table.
                // A malformed entry is treated as an empty glyph.
                if (end < start || end > _length)
                {
                    continue;
                }

                long glyphEnd = (long)_offset + end;
                _reader.BaseStream.Position = (long)_offset + start;
                try
                {
                    glyphs[i] = GlyphDeserializer.Deserialize(_reader, glyphEnd);
                }
                catch (InvalidDataException)
                {
                    // The glyph data does not fit within its loca range - treat as empty glyph.
                    glyphs[i] = null;
                }
            }
            _reader.SetContext(string.Empty);
            return new GlyfTable(_settings) { Glyphs = new List<Glyph>(glyphs) };
        }
    }
}
