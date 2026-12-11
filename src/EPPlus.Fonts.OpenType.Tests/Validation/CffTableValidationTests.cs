/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/09/2026         EPPlus Software AB           CFF table validation
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.FontValidation;
using EPPlus.Fonts.OpenType.Tables.Cff;
using System.IO;
using System.Linq;
using static EPPlus.Fonts.OpenType.Tests.CffTestFontBuilder;

namespace EPPlus.Fonts.OpenType.Tests.Validation
{
    [TestClass]
    public class CffTableValidationTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private static byte[] SourceSans3Bytes()
        {
            return File.ReadAllBytes(Path.Combine(FontFolder, "SourceSans3-Regular.otf"));
        }

        [TestMethod]
        public void CffTable_Validation_ShouldPass()
        {
            var font = new OpenTypeFont(SourceSans3Bytes());
            var validator = new CffTableValidator();
            var context = new FontValidationContext(font);

            var result = validator.Validate(font.CffTable, context);

            Assert.IsTrue(result.IsValid, "CFF validation failed for a known good font.");
        }

        [TestMethod]
        public void CffTable_GlyphCountDiffersFromMaxp_IsError()
        {
            var font = new OpenTypeFont(ReplaceCff(SourceSans3Bytes(), BuildCff(true, CharsetFormat0(10, 20, 21, 5), 5)));
            var validator = new CffTableValidator();

            var result = validator.Validate(font.CffTable, new FontValidationContext(font));

            Assert.IsFalse(result.IsValid);
            Assert.IsTrue(result.Errors.Any(e => e.Message.Contains("maxp.numGlyphs")));
        }
    }
}
