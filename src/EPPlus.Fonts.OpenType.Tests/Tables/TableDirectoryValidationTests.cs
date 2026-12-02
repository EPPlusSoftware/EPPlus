/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Tests for table directory validation
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Scanner;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.IO;
using System.Text;

namespace EPPlus.Fonts.OpenType.Tests.Tables
{
    /// <summary>
    /// Tests that table records pointing outside the font data, a table directory that does not
    /// fit, and duplicate table tags are rejected with InvalidDataException, both when a font is
    /// loaded and when a font file is scanned.
    /// </summary>
    [TestClass]
    public class TableDirectoryValidationTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private static byte[] LoadRoboto()
        {
            return File.ReadAllBytes(Path.Combine(FontFolder, "Roboto-Regular.ttf"));
        }

        private static void WriteUInt32(byte[] b, int pos, uint v)
        {
            b[pos] = (byte)(v >> 24);
            b[pos + 1] = (byte)(v >> 16);
            b[pos + 2] = (byte)(v >> 8);
            b[pos + 3] = (byte)v;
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

        /// <summary>Roboto with the name table's length set to almost 2 GB.</summary>
        private static byte[] RobotoWithHugeNameLength()
        {
            var bytes = LoadRoboto();
            WriteUInt32(bytes, RecordPosition(bytes, "name") + 12, 0x7FFFFF78);
            return bytes;
        }

        [TestMethod]
        [Timeout(5000)]
        public void Constructor_TableLengthBeyondData_Throws()
        {
            var bytes = RobotoWithHugeNameLength();

            var ex = Assert.ThrowsExactly<InvalidDataException>(() => new OpenTypeFont(bytes));
            StringAssert.Contains(ex.Message, "name");
        }

        [TestMethod]
        [Timeout(5000)]
        public void Constructor_TableOffsetBeyondData_Throws()
        {
            var bytes = LoadRoboto();
            WriteUInt32(bytes, RecordPosition(bytes, "post") + 8, (uint)bytes.Length);

            var ex = Assert.ThrowsExactly<InvalidDataException>(() => new OpenTypeFont(bytes));
            StringAssert.Contains(ex.Message, "post");
        }

        [TestMethod]
        [Timeout(5000)]
        public void Constructor_DirectoryBeyondData_Throws()
        {
            // A 20-byte font whose header claims 10 tables (160 bytes of directory).
            var bytes = new byte[20];
            WriteUInt32(bytes, 0, 0x00010000);
            bytes[4] = 0;
            bytes[5] = 10;

            Assert.ThrowsExactly<InvalidDataException>(() => new OpenTypeFont(bytes));
        }

        [TestMethod]
        [Timeout(5000)]
        public void Constructor_DuplicateTag_Throws()
        {
            var bytes = LoadRoboto();
            int post = RecordPosition(bytes, "post");
            Encoding.ASCII.GetBytes("name").CopyTo(bytes, post);

            var ex = Assert.ThrowsExactly<InvalidDataException>(() => new OpenTypeFont(bytes));
            StringAssert.Contains(ex.Message, "more than once");
        }

        [TestMethod]
        [Timeout(5000)]
        public void ScanSingleFace_TableLengthBeyondFile_Throws()
        {
            string path = Path.Combine(Path.GetTempPath(), "epplus-dirtest-" + Guid.NewGuid().ToString("N") + ".ttf");
            try
            {
                File.WriteAllBytes(path, RobotoWithHugeNameLength());

                Assert.ThrowsExactly<InvalidDataException>(() => FontScannerV2Core.ScanSingleFace(path, 0));
            }
            finally
            {
                File.Delete(path);
            }
        }

        [TestMethod]
        [Timeout(5000)]
        public void GetAllScannedFontsInPath_CorruptFont_IsSkipped()
        {
            string dir = Path.Combine(Path.GetTempPath(), "epplus-dirtest-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            try
            {
                File.WriteAllBytes(Path.Combine(dir, "corrupt.ttf"), RobotoWithHugeNameLength());
                File.WriteAllBytes(Path.Combine(dir, "valid.ttf"), LoadRoboto());

                var faces = FontScannerV2.GetAllScannedFontsInPath(dir);

                Assert.AreEqual(1, faces.Count);
                Assert.AreEqual("valid.ttf", Path.GetFileName(faces[0].FilePath));
                Assert.AreEqual("Roboto", faces[0].FamilyName);
            }
            finally
            {
                Directory.Delete(dir, true);
            }
        }
    }
}
