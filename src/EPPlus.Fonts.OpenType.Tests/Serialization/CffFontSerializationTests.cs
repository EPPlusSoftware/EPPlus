/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/09/2026         EPPlus Software AB           Serializing fonts with CFF outlines
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Scanner;
using EPPlus.Fonts.OpenType.Tables;
using System.IO;

namespace EPPlus.Fonts.OpenType.Tests.Serialization
{
    /// <summary>
    /// A font with CFF outlines cannot be subset, so the PDF export embeds the whole font as
    /// returned by <see cref="OpenTypeFont.Serialize"/>. The serialized font must still be an
    /// OpenType font with CFF outlines: sfnt version 'OTTO', with the CFF table unchanged.
    /// </summary>
    [TestClass]
    public class CffFontSerializationTests : FontTestBase
    {
        private const uint SfntVersionTrueType = 0x00010000;
        private const uint SfntVersionOtto = 0x4F54544F; // 'OTTO'

        public override TestContext? TestContext { get; set; }

        private OpenTypeFont LoadCffFont()
        {
            return new OpenTypeFont(File.ReadAllBytes(Path.Combine(FontFolder, "SourceSans3-Regular.otf")));
        }

        private static uint ReadSfntVersion(byte[] bytes)
        {
            return ((uint)bytes[0] << 24) | ((uint)bytes[1] << 16) | ((uint)bytes[2] << 8) | bytes[3];
        }

        [TestMethod]
        public void Serialize_CffFont_KeepsOttoSfntVersion()
        {
            var font = LoadCffFont();

            var bytes = font.Serialize();

            Assert.AreEqual(SfntVersionOtto, ReadSfntVersion(bytes),
                "A font with a CFF table must be serialized with sfnt version 'OTTO', not as TrueType.");
        }

        [TestMethod]
        public void Serialize_CffFont_RoundTripsAsOtfWithUnchangedCffTable()
        {
            var font = LoadCffFont();

            var roundTripped = new OpenTypeFont(font.Serialize());

            Assert.AreEqual(FontFormat.Otf, roundTripped.Format);
            Assert.IsTrue(roundTripped.TableRecords.ContainsKey(TableNames.Cff));
            CollectionAssert.AreEqual(font.GetTableData(TableNames.Cff), roundTripped.GetTableData(TableNames.Cff));
        }

        [TestMethod]
        public void Serialize_TrueTypeFont_KeepsTrueTypeSfntVersion()
        {
            var font = new OpenTypeFont(File.ReadAllBytes(Path.Combine(FontFolder, "Roboto-Regular.ttf")));

            var bytes = font.Serialize();

            Assert.AreEqual(SfntVersionTrueType, ReadSfntVersion(bytes));
        }
    }
}
