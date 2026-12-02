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
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Coverage;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Coverage.IO;
using EPPlus.Fonts.OpenType.Tables.Gsub.Data.Lookups;
using System.Collections.Generic;
using System.IO;

namespace EPPlus.Fonts.OpenType.Tables.Gsub.IO
{
    internal class LigatureSubstSubTableDeserializer
    {
        private readonly FontsBinaryReader _reader;

        public LigatureSubstSubTableDeserializer(FontsBinaryReader reader)
        {
            _reader = reader;
        }

        public LigatureSubstSubTable Deserialize(long subTableStartOffset)
        {
            _reader.BaseStream.Seek(subTableStartOffset, SeekOrigin.Begin);

            LigatureSubstSubTable subTable = new LigatureSubstSubTable();

            // USHORT SubtableFormat (should be 1 for Format 1)
            subTable.SubtableFormat = _reader.ReadUInt16BigEndian();

            // USHORT CoverageOffset (relative to subTableStartOffset)
            ushort coverageOffset = _reader.ReadUInt16BigEndian();

            // USHORT LigSetCount
            ushort ligSetCount = _reader.ReadUInt16BigEndian();

            // Read LigatureSetOffsets (USHORT array, relative to subTableStartOffset)
            ushort[] ligSetOffsets = new ushort[ligSetCount];
            for (int i = 0; i < ligSetCount; i++)
            {
                ligSetOffsets[i] = _reader.ReadUInt16BigEndian();
            }

            // 1. Deserialize CoverageTable (New logic)
            if (coverageOffset > 0)
            {
                long coverageAbsoluteStart = subTableStartOffset + coverageOffset;
                _reader.BaseStream.Seek(coverageAbsoluteStart, SeekOrigin.Begin);

                // Peek at the CoverageFormat to select the correct Deserializer
                ushort coverageFormat = _reader.ReadUInt16BigEndian();
                _reader.BaseStream.Seek(coverageAbsoluteStart, SeekOrigin.Begin); // Rewind

                if (coverageFormat == 1)
                {
                    var covDeserializer = new CoverageTableFormat1Deserializer(_reader);
                    subTable.Coverage = covDeserializer.Deserialize(coverageAbsoluteStart);
                }
                else if (coverageFormat == 2)
                {
                    var covDeserializer = new CoverageTableFormat2Deserializer(_reader);
                    subTable.Coverage = covDeserializer.Deserialize(coverageAbsoluteStart);
                }
                // Handle unsupported formats if necessary
            }

            // 2. Deserialize LigatureSetTables
            long currentPosition = _reader.BaseStream.Position;
            ushort[] coveredGlyphs = FirstCoveredGlyphs(subTable.Coverage, ligSetCount);

            if (coveredGlyphs.Length != ligSetCount)
            {
                // Log or handle error: CoverageTable must match LigatureSetCount
            }

            var ligSetDeserializer = new LigatureSetTableDeserializer(_reader); // Assuming you create this in the next step

            for (int i = 0; i < ligSetCount; i++)
            {
                // Navigate to LigatureSetTable: SubTable Start + LigatureSet Offset
                long ligSetAbsoluteStart = subTableStartOffset + ligSetOffsets[i];

                LigatureSetTable ligSet = ligSetDeserializer.Deserialize(ligSetAbsoluteStart);

                // Map LigatureSetTable to the BaseGlyph ID using the index (i) from CoverageTable
                if (coveredGlyphs.Length > i)
                {
                    ushort baseGlyphID = coveredGlyphs[i];
                    // A glyph listed twice in the coverage is invalid; keep the first ligature set.
                    if (!subTable.LigatureSets.ContainsKey(baseGlyphID))
                        subTable.LigatureSets.Add(baseGlyphID, ligSet);
                }
            }

            // Restore position to after the offset array (optional, but clean)
            _reader.BaseStream.Seek(currentPosition, SeekOrigin.Begin);

            return subTable;
        }

        /// <summary>
        /// Returns the first <paramref name="count"/> covered glyphs, in coverage order. Only that many
        /// are needed (one per ligature set), so overlapping or huge format 2 ranges are not expanded.
        /// </summary>
        private static ushort[] FirstCoveredGlyphs(CoverageTable coverage, int count)
        {
            var result = new List<ushort>(count);
            if (coverage is CoverageTableFormat1 f1 && f1.GlyphArray != null)
            {
                for (int i = 0; i < f1.GlyphArray.Length && result.Count < count; i++)
                    result.Add(f1.GlyphArray[i]);
            }
            else if (coverage is CoverageTableFormat2 f2 && f2.RangeRecords != null)
            {
                foreach (var range in f2.RangeRecords)
                {
                    for (int g = range.StartGlyphID; g <= range.EndGlyphID && result.Count < count; g++)
                        result.Add((ushort)g);
                    if (result.Count == count) break;
                }
            }
            return result.ToArray();
        }
    }
}
