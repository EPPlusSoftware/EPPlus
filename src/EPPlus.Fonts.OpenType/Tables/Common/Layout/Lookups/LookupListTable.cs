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
using System.Collections.Generic;
using System.IO;
using EPPlus.Fonts.OpenType.Subsetting;

namespace EPPlus.Fonts.OpenType.Tables.Common.Layout.Lookups
{
    /// <summary>
    /// Represents the Lookup List table in GSUB, which contains all the lookups used for substitutions.
    /// </summary>
    public class LookupListTable : FontTableElement
    {
        /// <summary>
        /// Gets or sets the list of lookups.
        /// </summary>
        public List<LookupTable> Lookups { get; set; } = new List<LookupTable>();

        /// <summary>
        /// Lookup type of an Extension lookup in the table this list belongs to: 7 in GSUB, 9 in GPOS.
        /// Set by GsubTable and GposTable before serialization. 0 means unknown, and then the list is
        /// always written with 16-bit offsets only.
        /// </summary>
        internal ushort ExtensionLookupType { get; set; }

        internal override void Serialize(FontsBinaryWriter writer)
        {
            // Lookups and subtables are referenced with 16-bit offsets. When the list is too large for
            // that (subsets of large fonts, whose original used Extension lookups for the same reason),
            // every lookup is written as an Extension lookup with 32-bit offsets to its subtables.
            if (ExtensionLookupType != 0 && TrySerializeAsExtensionLookups(writer))
                return;

            SerializeWith16BitOffsets(writer);
        }

        private void SerializeWith16BitOffsets(FontsBinaryWriter writer)
        {
            long startPos = writer.BaseStream.Position;

            // 1. Write LookupCount
            writer.WriteUInt16BigEndian((ushort)Lookups.Count);

            // 2. Placeholders for LookupOffsets
            long offsetArrayStart = writer.BaseStream.Position;
            for (int i = 0; i < Lookups.Count; i++)
            {
                writer.WriteUInt16BigEndian(0);
            }

            // 3. Serialize Lookups and backfill offsets
            for (int i = 0; i < Lookups.Count; i++)
            {
                long currentPos = writer.BaseStream.Position;
                long offsetInArray = offsetArrayStart + (i * 2);

                this.WriteRelativeOffset(writer, startPos, offsetInArray);
                Lookups[i].Serialize(writer);
            }
        }

        private sealed class SerializedLookup
        {
            public LookupTable Lookup;
            public ushort InnerLookupType;
            public readonly List<byte[]> SubTables = new List<byte[]>();
            public long SizeWith16BitOffsets;
            public bool SubTablesFit = true;
        }

        /// <summary>
        /// Writes the list as Extension lookups if it does not fit with 16-bit offsets. Returns false,
        /// without writing anything, if it fits (the list is then written exactly as before) or if it
        /// cannot be written as Extension lookups.
        /// </summary>
        private bool TrySerializeAsExtensionLookups(FontsBinaryWriter writer)
        {
            // Serialize every subtable on its own so all sizes are known before anything is written.
            // Subtables use offsets relative to their own start, so their bytes can be moved as is.
            var lookups = new List<SerializedLookup>();
            foreach (var lookup in Lookups)
            {
                var serialized = new SerializedLookup { Lookup = lookup, InnerLookupType = lookup.LookupType };
                long size = LookupHeaderSize(lookup);
                foreach (var subTable in lookup.SubTables)
                {
                    FontTableElement inner = subTable;
                    if (subTable is ExtensionSubTableBase extension)
                    {
                        inner = extension.ExtendedSubTable;
                        serialized.InnerLookupType = extension.ExtensionLookupType;
                    }
                    if (inner == null)
                        return false;

                    byte[] bytes = SerializeElement(inner);
                    // The 16-bit offset points at the start of the subtable, so the start must fit.
                    if (size > ushort.MaxValue)
                        serialized.SubTablesFit = false;
                    size += subTable is ExtensionSubTableBase ? 8 + bytes.Length : bytes.Length;
                    serialized.SubTables.Add(bytes);
                }
                // A lookup of the Extension type whose subtables are not Extension subtables (GPOS
                // lookups as loaded from a font file) has no known inner type.
                if (serialized.InnerLookupType == ExtensionLookupType)
                    return false;

                serialized.SizeWith16BitOffsets = size;
                lookups.Add(serialized);
            }

            if (FitsWith16BitOffsets(lookups))
                return false;

            // Lookup headers and the 8-byte Extension subtables come first; they must fit 16-bit offsets.
            long headersSize = 2 + 2L * lookups.Count;
            foreach (var serialized in lookups)
                headersSize += LookupHeaderSize(serialized.Lookup) + 8L * serialized.SubTables.Count;
            if (headersSize > ushort.MaxValue)
                return false;

            long listStart = writer.BaseStream.Position;
            writer.WriteUInt16BigEndian((ushort)lookups.Count);
            long lookupOffsetsPos = writer.BaseStream.Position;
            for (int i = 0; i < lookups.Count; i++)
                writer.WriteUInt16BigEndian(0);

            var pending = new List<KeyValuePair<long, byte[]>>(); // Extension subtable position, subtable bytes
            for (int i = 0; i < lookups.Count; i++)
            {
                var serialized = lookups[i];
                var lookup = serialized.Lookup;
                long lookupStart = writer.BaseStream.Position;
                WriteUInt16At(writer, lookupOffsetsPos + 2 * i, (ushort)(lookupStart - listStart));

                writer.WriteUInt16BigEndian(ExtensionLookupType);
                writer.WriteUInt16BigEndian(lookup.LookupFlag);
                writer.WriteUInt16BigEndian((ushort)serialized.SubTables.Count);
                long subTableOffsetsPos = writer.BaseStream.Position;
                for (int k = 0; k < serialized.SubTables.Count; k++)
                    writer.WriteUInt16BigEndian(0);
                if ((lookup.LookupFlag & 0x0010) != 0)
                    writer.WriteUInt16BigEndian(lookup.MarkFilteringSet);

                for (int k = 0; k < serialized.SubTables.Count; k++)
                {
                    long extensionStart = writer.BaseStream.Position;
                    WriteUInt16At(writer, subTableOffsetsPos + 2 * k, (ushort)(extensionStart - lookupStart));
                    writer.WriteUInt16BigEndian(1);                         // Extension format
                    writer.WriteUInt16BigEndian(serialized.InnerLookupType);
                    writer.WriteUInt32BigEndian(0);                         // 32-bit offset, written below
                    pending.Add(new KeyValuePair<long, byte[]>(extensionStart, serialized.SubTables[k]));
                }
            }

            foreach (var item in pending)
            {
                long subTableStart = writer.BaseStream.Position;
                writer.BaseStream.Seek(item.Key + 4, SeekOrigin.Begin);
                writer.WriteUInt32BigEndian((uint)(subTableStart - item.Key));
                writer.BaseStream.Seek(subTableStart, SeekOrigin.Begin);
                writer.Write(item.Value);
            }

            return true;
        }

        /// <summary>True if every lookup and subtable offset of the 16-bit layout is at most 65535.</summary>
        private static bool FitsWith16BitOffsets(List<SerializedLookup> lookups)
        {
            long lookupStart = 2 + 2L * lookups.Count;
            foreach (var serialized in lookups)
            {
                if (lookupStart > ushort.MaxValue || !serialized.SubTablesFit)
                    return false;
                lookupStart += serialized.SizeWith16BitOffsets;
            }
            return true;
        }

        private static long LookupHeaderSize(LookupTable lookup)
        {
            return 6 + 2L * lookup.SubTables.Count + ((lookup.LookupFlag & 0x0010) != 0 ? 2 : 0);
        }

        private static byte[] SerializeElement(FontTableElement element)
        {
            using (var stream = new MemoryStream())
            using (var elementWriter = new FontsBinaryWriter(stream))
            {
                element.Serialize(elementWriter);
                elementWriter.Flush();
                return stream.ToArray();
            }
        }

        private static void WriteUInt16At(FontsBinaryWriter writer, long position, ushort value)
        {
            long current = writer.BaseStream.Position;
            writer.BaseStream.Seek(position, SeekOrigin.Begin);
            writer.WriteUInt16BigEndian(value);
            writer.BaseStream.Seek(current, SeekOrigin.Begin);
        }

        /// <summary>
        /// Rewrites the lookup list. Note that in a full implementation, 
        /// removing lookups might require remapping indexes in Features.
        /// </summary>
        internal LookupRewriteResult Rewrite(FontSubsettingContext context)
        {
            var result = new LookupRewriteResult
            {
                NewLookupList = new LookupListTable(),
                OldToNewIndexMap = new Dictionary<int, int>()
            };

            for (int i = 0; i < this.Lookups.Count; i++)
            {
                var oldLookup = this.Lookups[i];

                var rewrittenLookup = context.GsubProcessor.RewriteLookup(context, oldLookup);

                if (rewrittenLookup != null && rewrittenLookup.SubTables.Count > 0)
                {
                    int newIndex = result.NewLookupList.Lookups.Count;
                    result.NewLookupList.Lookups.Add(rewrittenLookup);
                    result.OldToNewIndexMap[i] = newIndex;
                }
            }

            // Contextual subtables still reference lookups by their original index. The new
            // lookup order is only known now, after all lookups have been rewritten.
            result.NewLookupList.RemapLookupRecords(result.OldToNewIndexMap);

            return result;
        }

        /// <summary>
        /// Remaps lookup records in all contextual subtables of this list, including subtables
        /// wrapped in Extension lookups. Must only be called on a rewritten (subset) list.
        /// </summary>
        internal void RemapLookupRecords(Dictionary<int, int> oldToNewIndexMap)
        {
            foreach (LookupTable lookup in this.Lookups)
            {
                foreach (FontTableElement subTable in lookup.SubTables)
                {
                    FontTableElement target = subTable;
                    ExtensionSubTableBase extension = target as ExtensionSubTableBase;
                    if (extension != null)
                    {
                        target = extension.ExtendedSubTable;
                    }

                    ILookupRecordContainer container = target as ILookupRecordContainer;
                    if (container != null)
                    {
                        container.RemapLookupListIndices(oldToNewIndexMap);
                    }
                }
            }
        }
    }
}