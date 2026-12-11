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
  12/04/2026         EPPlus Software AB           Glyphs are parsed on first access
 *************************************************************************************************/


using System.Linq;

namespace EPPlus.Fonts.OpenType.Tables.Glyph
{
    /// <summary>
    /// Creates the glyf table without parsing any glyphs. Each glyph is parsed on first access,
    /// see <see cref="GlyfTable"/>.
    /// </summary>
    internal class GlyfTableLoader : TableLoader<GlyfTable>
    {
        private readonly uint[] _glyphOffsets;
        private readonly TableLoaderSettings _settings;

        public GlyfTableLoader(TableLoaderSettings settings) : base(settings, TableNames.Glyf)
        {
            _glyphOffsets = TableLoaders.GetLocaTableLoader(settings).Load().Offsets.ToArray();
            _settings = settings;
        }

        protected override GlyfTable LoadInternal()
        {
            return new GlyfTable(_settings.TableReaderFactory, _offset, _length, _glyphOffsets);
        }
    }
}
