/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  11/30/2026         EPPlus Software AB           Tests for glyf data bounded by loca ranges
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Glyph.Serialization;
using EPPlus.Fonts.OpenType.Tables.Head;
using EPPlus.Fonts.OpenType.Tests.Helpers;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tests.Tables
{
    /// <summary>
    /// Tests that glyph data is only read within the glyph's own loca range, and that
    /// malformed loca entries are treated as empty glyphs instead of being parsed.
    /// </summary>
    [TestClass]
    public class GlyfBoundsTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private static void WriteUInt16(List<byte> bytes, int v)
        {
            bytes.Add((byte)(v >> 8));
            bytes.Add((byte)v);
        }

        private static void WriteGlyphHeader(List<byte> bytes, short numberOfContours)
        {
            WriteUInt16(bytes, (ushort)numberOfContours);
            for (int i = 0; i < 4; i++) WriteUInt16(bytes, 0); // xMin, yMin, xMax, yMax
        }

        // ---------------------------------------------------------------------------------
        // Unit tests - glyph bytes built by hand
        // ---------------------------------------------------------------------------------

        [TestMethod]
        public void Deserialize_SimpleGlyphFlagsBeyondGlyphEnd_Throws()
        {
            var bytes = new List<byte>();
            WriteGlyphHeader(bytes, 1);
            WriteUInt16(bytes, 65535);  // endPtsOfContours[0] -> 65536 points
            WriteUInt16(bytes, 0);      // instructionLength
            for (int i = 0; i < 300; i++)
            {
                bytes.Add(0x39);        // onCurve | repeat | xSame | ySame (no coordinate bytes)
                bytes.Add(255);         // repeat count
            }

            long glyphEnd = 14 + 4;     // header + endPts + instrLen + two flag runs
            using var reader = new FontsBinaryReader(new MemoryStream(bytes.ToArray()));

            Assert.ThrowsExactly<InvalidDataException>(() => GlyphDeserializer.Deserialize(reader, glyphEnd));
        }

        [TestMethod]
        public void Deserialize_CompositeComponentsBeyondGlyphEnd_Throws()
        {
            const int MoreComponents = 0x0020;
            var bytes = new List<byte>();
            WriteGlyphHeader(bytes, -1);
            for (int i = 0; i < 100; i++)
            {
                WriteUInt16(bytes, MoreComponents); // flags (byte arguments)
                WriteUInt16(bytes, 1);              // glyphIndex
                bytes.Add(0);                       // arg1
                bytes.Add(0);                       // arg2
            }

            long glyphEnd = 10 + 12;    // header + two components
            using var reader = new FontsBinaryReader(new MemoryStream(bytes.ToArray()));

            Assert.ThrowsExactly<InvalidDataException>(() => GlyphDeserializer.Deserialize(reader, glyphEnd));
        }

        [TestMethod]
        public void Deserialize_ValidSimpleGlyph_ReadsWithinRange()
        {
            var bytes = new List<byte>();
            WriteGlyphHeader(bytes, 1);
            WriteUInt16(bytes, 2);      // endPtsOfContours[0] -> 3 points
            WriteUInt16(bytes, 0);      // instructionLength
            for (int i = 0; i < 3; i++)
                bytes.Add(0x37);        // onCurve | xShort | yShort | xPositive | yPositive
            bytes.AddRange(new byte[] { 0, 10, 0 });   // x deltas
            bytes.AddRange(new byte[] { 0, 0, 10 });   // y deltas

            long glyphEnd = bytes.Count;
            using var reader = new FontsBinaryReader(new MemoryStream(bytes.ToArray()));

            var glyph = GlyphDeserializer.Deserialize(reader, glyphEnd);

            Assert.IsNotNull(glyph.SimpleData);
            Assert.AreEqual((ushort)2, glyph.SimpleData.EndPtsOfContours[0]);
            Assert.AreEqual(3, glyph.SimpleData.Flags.Count);
            Assert.AreEqual(glyphEnd, reader.BaseStream.Position);
        }

        // ---------------------------------------------------------------------------------
        // Integration tests - Roboto-Regular.ttf with a patched loca table
        // ---------------------------------------------------------------------------------

        private static byte[] LoadRobotoBytes(out int locaOffset, out int numGlyphs)
        {
            var bytes = File.ReadAllBytes(Path.Combine(FontFolder, "Roboto-Regular.ttf"));
            var original = new OpenTypeFont(bytes);
            Assert.AreEqual(HeadTable.IndexToLocFormats.Offset16, original.HeadTable.IndexToLocFormat,
                "These tests patch a short (Offset16) loca table.");

            numGlyphs = original.MaxpTable.numGlyphs;
            FontTestHelper.FindTableInDirectory(bytes, "loca", out locaOffset, out _);
            return bytes;
        }

        private static int ReadLoca16(byte[] bytes, int locaOffset, int index)
        {
            int pos = locaOffset + index * 2;
            return (bytes[pos] << 8) | bytes[pos + 1];
        }

        private static void WriteLoca16(byte[] bytes, int locaOffset, int index, int value)
        {
            int pos = locaOffset + index * 2;
            bytes[pos] = (byte)(value >> 8);
            bytes[pos + 1] = (byte)value;
        }

        [TestMethod]
        public void Load_LocaOffsetsNotAscending_GlyphIsNullOthersLoad()
        {
            var bytes = LoadRobotoBytes(out int locaOffset, out int numGlyphs);
            var original = new OpenTypeFont((byte[])bytes.Clone());
            var originalA = original.GlyfTable.GetGlyph(37); // 'A'

            // Make the last glyph's end lower than its start.
            int lastStart = ReadLoca16(bytes, locaOffset, numGlyphs - 1);
            WriteLoca16(bytes, locaOffset, numGlyphs, lastStart - 1);

            var font = new OpenTypeFont(bytes);
            var glyf = font.GlyfTable;

            Assert.IsNotNull(original.GlyfTable.GetGlyph((ushort)(numGlyphs - 1)));
            Assert.IsNull(glyf.GetGlyph((ushort)(numGlyphs - 1)));

            var patchedA = glyf.GetGlyph(37);
            Assert.IsNotNull(patchedA);
            CollectionAssert.AreEqual(originalA.SimpleData.XBytes, patchedA.SimpleData.XBytes);
            CollectionAssert.AreEqual(originalA.SimpleData.YBytes, patchedA.SimpleData.YBytes);
        }

        [TestMethod]
        public void Load_LocaWithTinyOverlappingRegions_StopsAtEachGlyphRange()
        {
            var bytes = LoadRobotoBytes(out int locaOffset, out int numGlyphs);
            var original = new OpenTypeFont((byte[])bytes.Clone());
            int originalNonEmpty = original.GlyfTable.Glyphs.Count(g => g != null);

            // Ascending entries 16 bytes apart for the first glyphs: each gets a range too small for
            // its real data, so parsing must stop at the range end instead of reading further. The
            // remaining glyphs get empty ranges and are not parsed.
            const int Broken = 64;
            const int RangeLength = 16;
            for (int i = 0; i <= numGlyphs; i++)
                WriteLoca16(bytes, locaOffset, i, System.Math.Min(i, Broken) * RangeLength / 2); // short loca stores offset / 2

            var font = new OpenTypeFont(bytes);
            var glyf = font.GlyfTable;

            Assert.IsNotNull(glyf);
            Assert.IsTrue(glyf.Glyphs.Count(g => g != null) < originalNonEmpty);
            for (int i = 0; i < Broken; i++)
            {
                var glyph = glyf.Glyphs[i];
                Assert.IsTrue(glyph == null || glyph.GetSize() <= RangeLength,
                    "Glyph " + i + " was read beyond its " + RangeLength + " byte range.");
            }
        }
    }
}
