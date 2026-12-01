/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Tests for the read budget of cmap, kern and name
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Scanner;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.IO;
using System.Text;

namespace EPPlus.Fonts.OpenType.Tests.Tables
{
    /// <summary>
    /// Tests that cmap, kern and name tables whose offsets make the parser read the same data over
    /// and over are stopped by the read budget. kern is optional and is ignored with a warning;
    /// a font cannot be used without cmap or name, so the font is rejected with InvalidDataException.
    /// The malformed fonts are Roboto-Regular.ttf with one table replaced.
    /// </summary>
    [TestClass]
    public class BasicTableReadBudgetTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private static byte[] LoadRoboto()
        {
            return File.ReadAllBytes(Path.Combine(FontFolder, "Roboto-Regular.ttf"));
        }

        private static void WriteUInt16(byte[] b, int pos, int v)
        {
            b[pos] = (byte)(v >> 8);
            b[pos + 1] = (byte)v;
        }

        private static void WriteUInt32(byte[] b, int pos, uint v)
        {
            b[pos] = (byte)(v >> 24);
            b[pos + 1] = (byte)(v >> 16);
            b[pos + 2] = (byte)(v >> 8);
            b[pos + 3] = (byte)v;
        }

        private static uint ReadUInt32(byte[] b, int pos)
        {
            return (uint)((b[pos] << 24) | (b[pos + 1] << 16) | (b[pos + 2] << 8) | b[pos + 3]);
        }

        /// <summary>Returns the position of the table record with the given tag in the table directory.</summary>
        private static int RecordPosition(byte[] font, string tag)
        {
            int numTables = (font[4] << 8) | font[5];
            for (int i = 0; i < numTables; i++)
            {
                int record = 12 + i * 16;
                if (Encoding.ASCII.GetString(font, record, 4) == tag)
                    return record;
            }
            throw new AssertFailedException("Table " + tag + " not found");
        }

        /// <summary>
        /// Points the table record <paramref name="tag"/> at the glyf table's data (about 125 KB),
        /// clears that data and returns its offset, so a large crafted table can be written there.
        /// </summary>
        private static int RedirectToGlyfArea(byte[] font, string tag, out int length)
        {
            int glyfRecord = RecordPosition(font, "glyf");
            int offset = (int)ReadUInt32(font, glyfRecord + 8);
            length = (int)ReadUInt32(font, glyfRecord + 12);
            int record = RecordPosition(font, tag);
            WriteUInt32(font, record + 8, (uint)offset);
            WriteUInt32(font, record + 12, (uint)length);
            Array.Clear(font, offset, length);
            return offset;
        }

        /// <summary>
        /// Roboto has no kern table, so the hdmx record (1304 bytes) is renamed to kern and filled with:
        /// 65535 subtables whose length is 0, so every one of them re-reads the same first subtable
        /// (214 pairs). Without a budget that is about 85 MB of reads and 14 million pairs.
        /// </summary>
        private static byte[] BuildFontWithAmplifyingKern()
        {
            var bytes = LoadRoboto();
            int record = RecordPosition(bytes, "hdmx");
            Encoding.ASCII.GetBytes("kern").CopyTo(bytes, record);
            int kern = (int)ReadUInt32(bytes, record + 8);
            int length = (int)ReadUInt32(bytes, record + 12);
            Array.Clear(bytes, kern, length);

            int pairCount = (length - 4 - 6 - 8) / 6;
            WriteUInt16(bytes, kern, 0);               // version
            WriteUInt16(bytes, kern + 2, 65535);       // nTables
            WriteUInt16(bytes, kern + 4, 0);           // subtable version
            WriteUInt16(bytes, kern + 6, 0);           // subtable length 0: the position never advances
            WriteUInt16(bytes, kern + 8, 0x0001);      // coverage: horizontal, format 0
            WriteUInt16(bytes, kern + 10, pairCount);  // nPairs (search fields left 0)
            for (int i = 0; i < pairCount; i++)
            {
                int pair = kern + 18 + 6 * i;
                WriteUInt16(bytes, pair, 1);           // left
                WriteUInt16(bytes, pair + 2, i + 2);   // right
                WriteUInt16(bytes, pair + 4, -10);     // value
            }
            return bytes;
        }

        /// <summary>
        /// cmap with one format 14 subtable: 200 variation selectors whose default UVS offsets all
        /// point to the same table of 17000 ranges. Without a budget that is about 13.6 MB of reads
        /// from a 125 KB table.
        /// </summary>
        private static byte[] BuildFontWithAmplifyingCmap()
        {
            const int selectorCount = 200;
            const int rangeCount = 17000;

            var bytes = LoadRoboto();
            int cmap = RedirectToGlyfArea(bytes, "cmap", out int length);

            int subtable = 12;
            int defaultUvs = 10 + 11 * selectorCount;          // relative to the subtable
            Assert.IsTrue(subtable + defaultUvs + 4 + 4 * rangeCount <= length, "The crafted cmap must fit.");

            WriteUInt16(bytes, cmap, 0);                       // version
            WriteUInt16(bytes, cmap + 2, 1);                   // numTables
            WriteUInt16(bytes, cmap + 4, 0);                   // platform: Unicode
            WriteUInt16(bytes, cmap + 6, 5);                   // encoding: variation sequences
            WriteUInt32(bytes, cmap + 8, (uint)subtable);

            int s = cmap + subtable;
            WriteUInt16(bytes, s, 14);                                     // format
            WriteUInt32(bytes, s + 2, (uint)(defaultUvs + 4 + 4 * rangeCount)); // length
            WriteUInt32(bytes, s + 6, selectorCount);
            for (int i = 0; i < selectorCount; i++)
            {
                int rec = s + 10 + 11 * i;
                int selector = 0xFE00 + i;                                 // varSelector (uint24)
                bytes[rec] = (byte)(selector >> 16);
                bytes[rec + 1] = (byte)(selector >> 8);
                bytes[rec + 2] = (byte)selector;
                WriteUInt32(bytes, rec + 3, (uint)defaultUvs);             // same table every time
                WriteUInt32(bytes, rec + 7, 0);                            // no non-default UVS
            }
            WriteUInt32(bytes, s + defaultUvs, rangeCount);
            for (int i = 0; i < rangeCount; i++)
            {
                int range = s + defaultUvs + 4 + 4 * i;
                int start = 0x4E00 + i;
                bytes[range] = (byte)(start >> 16);
                bytes[range + 1] = (byte)(start >> 8);
                bytes[range + 2] = (byte)start;
            }
            return bytes;
        }

        /// <summary>
        /// name table with 100 records that all point to the same 60000-byte string. Without a
        /// budget that is 6 MB of reads (and decoded strings) from a 125 KB table.
        /// </summary>
        private static byte[] BuildFontWithAmplifyingName()
        {
            const int recordCount = 100;
            const int stringLength = 60000;

            var bytes = LoadRoboto();
            int name = RedirectToGlyfArea(bytes, "name", out int length);

            int stringOffset = 6 + 12 * recordCount;
            Assert.IsTrue(stringOffset + stringLength <= length, "The crafted name table must fit.");

            WriteUInt16(bytes, name, 0);                       // format
            WriteUInt16(bytes, name + 2, recordCount);
            WriteUInt16(bytes, name + 4, stringOffset);
            for (int i = 0; i < recordCount; i++)
            {
                int rec = name + 6 + 12 * i;
                WriteUInt16(bytes, rec, 3);                    // platform: Windows
                WriteUInt16(bytes, rec + 2, 1);                // encoding: Unicode BMP
                WriteUInt16(bytes, rec + 4, 0x0409);           // language: en-US
                WriteUInt16(bytes, rec + 6, i);                // nameID
                WriteUInt16(bytes, rec + 8, stringLength);
                WriteUInt16(bytes, rec + 10, 0);               // same string every time
            }
            for (int i = 0; i < stringLength; i += 2)
                WriteUInt16(bytes, name + stringOffset + i, 'A');
            return bytes;
        }

        [TestMethod]
        [Timeout(5000)]
        public void Load_AmplifyingKern_TableIgnoredWithWarning()
        {
            var font = new OpenTypeFont(BuildFontWithAmplifyingKern());

            Assert.IsNull(font.KernTable);
            Assert.IsNotNull(font.CmapTable, "cmap is not affected and must still load.");
            Assert.IsNotNull(font.NameTable, "name is not affected and must still load.");

            var warnings = font.LoadWarnings;
            Assert.AreEqual(1, warnings.Length);
            StringAssert.Contains(warnings[0], "kern");
        }

        [TestMethod]
        [Timeout(5000)]
        public void Load_AmplifyingCmap_ThrowsInvalidDataException()
        {
            var bytes = BuildFontWithAmplifyingCmap();

            var ex = Assert.ThrowsExactly<InvalidDataException>(() =>
            {
                var font = new OpenTypeFont(bytes);
                _ = font.CmapTable;
            });
            StringAssert.Contains(ex.Message, "cmap");
        }

        [TestMethod]
        [Timeout(5000)]
        public void Load_AmplifyingName_ThrowsInvalidDataException()
        {
            var bytes = BuildFontWithAmplifyingName();

            var ex = Assert.ThrowsExactly<InvalidDataException>(() =>
            {
                var font = new OpenTypeFont(bytes);
                _ = font.NameTable;
            });
            StringAssert.Contains(ex.Message, "name");
        }

        [TestMethod]
        [Timeout(5000)]
        public void ScanSingleFace_AmplifyingName_ThrowsInvalidDataException()
        {
            string path = Path.Combine(Path.GetTempPath(), "epplus-budgettest-" + Guid.NewGuid().ToString("N") + ".ttf");
            try
            {
                File.WriteAllBytes(path, BuildFontWithAmplifyingName());

                var ex = Assert.ThrowsExactly<InvalidDataException>(() => FontScannerV2Core.ScanSingleFace(path, 0));
                StringAssert.Contains(ex.Message, "name");
            }
            finally
            {
                File.Delete(path);
            }
        }
    }
}
