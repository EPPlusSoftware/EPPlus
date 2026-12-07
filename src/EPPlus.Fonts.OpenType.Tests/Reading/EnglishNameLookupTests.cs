/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/04/2026         EPPlus Software AB           Tests for the English name lookup
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Name;
using System.IO;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tests.Reading
{
    [TestClass]
    public class EnglishNameLookupTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        [TestMethod]
        public void EveryTestFont_MatchesPreviousRule()
        {
            foreach (var file in Directory.GetFiles(FontFolder, "*.*tf"))
            {
                var font = new OpenTypeFont(File.ReadAllBytes(file));
                var name = Path.GetFileName(file);

                Assert.AreEqual(Expected(font, NameRecordTypes.FontFamilyName), font.GetEnglishFontFamilyName(), name);
                Assert.AreEqual(Expected(font, NameRecordTypes.FontSubfamilyName), font.GetEnglishFontSubFamilyName(), name);
                Assert.AreEqual(Expected(font, NameRecordTypes.FullFontName), font.GetEnglishFullFontFamilyName(), name);
            }
        }

        [TestMethod]
        public void FirstMatchOfAPriorityIsUsed_EvenWhenItsNameIsEmpty()
        {
            // The first Windows English record is empty. The rule takes the first record of each
            // priority, so the later non-empty Windows English record is NOT used; Mac English is.
            var font = FontWithRecords(
                Record(3, 0x0409, ""),
                Record(3, 0x0409, "Later Windows"),
                Record(1, 0, "Mac"),
                Record(0, 0, "Unicode"));

            Assert.AreEqual("Mac", font.GetEnglishFontFamilyName());
            Assert.AreEqual(Expected(font, NameRecordTypes.FontFamilyName), font.GetEnglishFontFamilyName());
        }

        [TestMethod]
        public void FallsBackThroughThePriorities()
        {
            Assert.AreEqual("Windows", FontWithRecords(Record(0, 0, "Unicode"), Record(1, 0, "Mac"), Record(3, 0x0409, "Windows")).GetEnglishFontFamilyName());
            Assert.AreEqual("Unicode", FontWithRecords(Record(3, 0x041D, "Swedish"), Record(0, 0, "Unicode")).GetEnglishFontFamilyName());
            Assert.AreEqual("Swedish", FontWithRecords(Record(3, 0x041D, "Swedish"), Record(1, 5, "Other Mac")).GetEnglishFontFamilyName());
            // The last resort is the first record of the type, even when its name is empty.
            Assert.AreEqual("", FontWithRecords(Record(3, 0x041D, ""), Record(1, 5, "Other Mac")).GetEnglishFontFamilyName());
            Assert.AreEqual("Other Mac", FontWithRecords(Record(1, 5, "Other Mac"), Record(3, 0x041D, "")).GetEnglishFontFamilyName());
            Assert.AreEqual("", FontWithRecords(Record(1, 5, ""), Record(0, 3, "Later")).GetEnglishFontFamilyName());
            Assert.AreEqual("", FontWithRecords().GetEnglishFontFamilyName());

            foreach (var records in new[]
            {
                new[] { Record(3, 0x041D, ""), Record(1, 5, "Other Mac") },
                new[] { Record(1, 5, "Other Mac"), Record(3, 0x041D, "") },
                new[] { Record(0, 0, ""), Record(3, 0x041D, "Swedish"), Record(1, 0, "") },
            })
            {
                var font = FontWithRecords(records);
                Assert.AreEqual(Expected(font, NameRecordTypes.FontFamilyName), font.GetEnglishFontFamilyName());
            }
        }

        private OpenTypeFont FontWithRecords(params NameRecord[] records)
        {
            var font = new OpenTypeFont(File.ReadAllBytes(Path.Combine(FontFolder, "Roboto-Regular.ttf")));
            font.NameTable.NameRecords = records;
            return font;
        }

        private static NameRecord Record(ushort platformId, ushort languageId, string name)
        {
            return new NameRecord
            {
                platformId = platformId,
                languageID = languageId,
                nameId = (ushort)NameRecordTypes.FontFamilyName,
                RecordType = NameRecordTypes.FontFamilyName,
                Name = name
            };
        }

        /// <summary>
        /// The previous implementation of the lookup, kept here as the reference.
        /// </summary>
        private static string Expected(OpenTypeFont font, NameRecordTypes recordType)
        {
            var records = font.NameTable.NameRecords;
            var windowsEnglish = records.FirstOrDefault(x => x.platformId == 3 && x.languageID == 0x0409 && x.RecordType == recordType);
            if (windowsEnglish != null && !string.IsNullOrEmpty(windowsEnglish.Name)) return windowsEnglish.Name;
            var macEnglish = records.FirstOrDefault(x => x.platformId == 1 && x.languageID == 0 && x.RecordType == recordType);
            if (macEnglish != null && !string.IsNullOrEmpty(macEnglish.Name)) return macEnglish.Name;
            var unicodeEnglish = records.FirstOrDefault(x => x.platformId == 0 && x.languageID == 0 && x.RecordType == recordType);
            if (unicodeEnglish != null && !string.IsNullOrEmpty(unicodeEnglish.Name)) return unicodeEnglish.Name;
            var anyWindows = records.FirstOrDefault(x => x.platformId == 3 && x.RecordType == recordType);
            if (anyWindows != null && !string.IsNullOrEmpty(anyWindows.Name)) return anyWindows.Name;
            var any = records.FirstOrDefault(x => x.RecordType == recordType);
            return any?.Name ?? string.Empty;
        }
    }
}
