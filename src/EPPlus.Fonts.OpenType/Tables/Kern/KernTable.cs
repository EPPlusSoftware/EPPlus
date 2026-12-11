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
  12/04/2026         EPPlus Software AB           Kerning pair lookup built once per table
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.TextShaping.Kerning;
using System.Collections.Generic;
using System.Threading;

namespace EPPlus.Fonts.OpenType.Tables.Kern
{
    public class KernTable : FontTableBase
    {
        public override string Name => TableNames.Kern;

        public override bool IsEssentialTable => false;

        public ushort version { get; set; }
        public ushort numberOfFormat0Tables { get; set; }

        public List<KernSubTable> SubTables { get; set; } = new List<KernSubTable>();

        private KernPairLookup _pairLookup;

        /// <summary>
        /// The kerning pairs for shaping, built on first use and shared by every shaper of the
        /// font. The table of a loaded font is not changed after loading; <see cref="Clear"/>
        /// discards the lookup.
        /// </summary>
        internal KernPairLookup GetPairLookup()
        {
            var lookup = Volatile.Read(ref _pairLookup);
            if (lookup == null)
            {
                lookup = KernPairLookup.Build(this);
                lookup = Interlocked.CompareExchange(ref _pairLookup, lookup, null) ?? lookup;
            }
            return lookup;
        }

        internal override void Clear()
        {
            _pairLookup = null;
            SubTables.Clear();
            version = 0;
            numberOfFormat0Tables = 0;
        }

        internal override void SerializeInternal(FontsBinaryWriter writer, FontSerializationContext context)
        {
            writer.WriteUInt16BigEndian(version);
            writer.WriteUInt16BigEndian((ushort)SubTables.Count);

            foreach (var subTable in SubTables)
            {
                subTable.Serialize(writer);
            }
        }
    }
}
