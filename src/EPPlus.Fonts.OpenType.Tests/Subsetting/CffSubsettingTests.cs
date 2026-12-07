/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/04/2026         EPPlus Software AB           Subsetting fonts with CFF outlines
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Subsetting;
using System;
using System.Collections.Generic;
using System.IO;

namespace EPPlus.Fonts.OpenType.Tests.Subsetting
{
    /// <summary>
    /// Only fonts with TrueType outlines (glyf) can be subset. A font with CFF outlines must be
    /// rejected with a NotSupportedException, not fail inside the subsetter.
    /// </summary>
    [TestClass]
    public class CffSubsettingTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private OpenTypeFont LoadCffFont()
        {
            return new OpenTypeFont(File.ReadAllBytes(Path.Combine(FontFolder, "SourceSans3-Regular.otf")));
        }

        [TestMethod]
        public void CreateSubset_CffFont_ThrowsNotSupported()
        {
            var font = LoadCffFont();

            var ex = Assert.ThrowsExactly<NotSupportedException>(() => font.CreateSubset("Hello"));
            StringAssert.Contains(ex.Message, "CFF");
        }

        [TestMethod]
        public void SubsetFontBuilder_CffFont_ThrowsNotSupported()
        {
            var font = LoadCffFont();

            Assert.ThrowsExactly<NotSupportedException>(
                () => new SubsetFontBuilder().CreateSubset(font, new[] { (int)'H', (int)'i' }));
        }

        [TestMethod]
        public void SingleFontSubsetter_CffFont_ReturnsOriginalFont()
        {
            // The PDF export embeds the whole font when it cannot be subset.
            var font = LoadCffFont();

            var result = new SingleFontSubsetter().Subset(font, new HashSet<int> { 'H', 'i' }, true);

            Assert.AreSame(font, result);
        }
    }
}
