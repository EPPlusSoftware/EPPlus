/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Tests for glyph IDs outside the font in subsetting
 *************************************************************************************************/
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.IO;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tests.Subsetting
{
    /// <summary>
    /// Tests that glyph IDs which a GSUB table references but which do not exist in the font are
    /// left out of the subset. Before, a substitution to every glyph ID (0-65535) made the glyph
    /// mapping loop wrap around its ushort counter and never finish.
    /// The font is Roboto-Regular.ttf with a crafted GSUB table appended to the end of the file.
    /// </summary>
    [TestClass]
    public class SubsetGlyphRangeTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        /// <summary>
        /// Roboto whose GSUB is replaced by one Multiple Substitution lookup that replaces the glyph
        /// for 'a' with <paramref name="sequence"/>.
        /// </summary>
        private static byte[] BuildFontWithMultipleSubst(ushort[] sequence)
        {
            var roboto = File.ReadAllBytes(Path.Combine(FontFolder, "Roboto-Regular.ttf"));
            return GsubTestFontBuilder.AppendMultipleSubst(roboto, 'a', sequence);
        }

        [TestMethod]
        [Timeout(10000)]
        public void CreateSubset_SubstitutionToEveryGlyphId_Completes()
        {
            // Glyphs 1..65535; together with .notdef that is every possible glyph ID.
            var sequence = Enumerable.Range(1, 65535).Select(g => (ushort)g).ToArray();
            var font = new OpenTypeFont(BuildFontWithMultipleSubst(sequence));
            int numGlyphs = font.MaxpTable.numGlyphs;

            var subset = font.CreateSubset("a".ToCharArray());

            Assert.IsTrue(subset.SubsetGlyphMapping.Keys.All(g => g < numGlyphs),
                "Only glyphs that exist in the font may be in the subset.");
            Assert.IsTrue(subset.MaxpTable.numGlyphs > 0 && subset.MaxpTable.numGlyphs <= numGlyphs);
            Assert.AreEqual(subset.SubsetGlyphMapping.Count, subset.MaxpTable.numGlyphs);
            Assert.IsTrue(subset.Serialize().Length > 0);
        }

        [TestMethod]
        [Timeout(10000)]
        public void CreateSubset_SubstitutionToMissingGlyphs_OnlyExistingGlyphsIncluded()
        {
            var font = new OpenTypeFont(BuildFontWithMultipleSubst(new ushort[] { 5, 60000, 60001 }));
            Assert.IsTrue(font.MaxpTable.numGlyphs < 60000);

            var subset = font.CreateSubset("a".ToCharArray());

            Assert.IsTrue(subset.SubsetGlyphMapping.ContainsKey(5));
            Assert.IsFalse(subset.SubsetGlyphMapping.ContainsKey(60000));
            Assert.IsFalse(subset.SubsetGlyphMapping.ContainsKey(60001));
            Assert.IsTrue(subset.Serialize().Length > 0);
        }
    }
}
