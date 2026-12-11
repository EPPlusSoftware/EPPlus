/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/09/2026         EPPlus Software AB           Symbol fallback and emoji sequences in a text font
  12/11/2026         EPPlus Software AB           Emoji sequences in vertical shaping
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.TextShaping;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml.Interfaces.Fonts;
using System.Collections.Generic;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tests.FallbackFonts
{
    /// <summary>
    /// Symbols and emoji sequences in text whose primary font (Roboto) has none of them. Symbols
    /// must come from the bundled Noto fonts, and every part of an emoji sequence must reach the
    /// emoji font, so that no part becomes .notdef. Uses only the test folder's fonts.
    /// </summary>
    [TestClass]
    public class SymbolAndEmojiClusterTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private const string FamilyZwj = "\U0001F468‍\U0001F469‍\U0001F467";     // 👨‍👩‍👧
        private const string SwedishFlag = "\U0001F1F8\U0001F1EA";                          // 🇸🇪
        private const string KeycapOne = "1️⃣";                                   // 1️⃣
        private const string RedHeart = "❤️";                                     // ❤️
        private const string ScotlandFlag = "\U0001F3F4\U000E0067\U000E0062\U000E0073\U000E0063\U000E0074\U000E007F";
        private const string ThumbsUpMediumSkin = "\U0001F44D\U0001F3FD";                  // 👍🏽

        private OpenTypeFont _roboto = null!;
        private OpenTypeFont _notoEmoji = null!;
        private TextShaper _shaper = null!;

        [TestInitialize]
        public void TestSetup()
        {
            _roboto = TestFolderEngine.LoadFont("Roboto", FontSubFamily.Regular);
            _notoEmoji = TestFolderEngine.LoadFont("Noto Emoji", FontSubFamily.Regular);
            _shaper = new TextShaper(TestFolderEngine, _roboto);
        }

        #region Classification

        [TestMethod]
        [DataRow(0x2190u)]   // Arrows
        [DataRow(0x2318u)]   // Miscellaneous Technical
        [DataRow(0x2460u)]   // Enclosed Alphanumerics
        [DataRow(0x2502u)]   // Box Drawing
        [DataRow(0x2600u)]   // Miscellaneous Symbols
        [DataRow(0x2713u)]   // Dingbats
        [DataRow(0x27F6u)]   // Supplemental Arrows-A
        [DataRow(0x2900u)]   // Supplemental Arrows-B
        [DataRow(0x2B50u)]   // Miscellaneous Symbols and Arrows
        public void Classify_SymbolBlocks_ReturnsSymbol(uint codePoint)
        {
            Assert.AreEqual(UnicodeScript.Symbol, UnicodeScriptClassifier.OfCodePoint(codePoint));
        }

        [TestMethod]
        [DataRow(0x1F1E6u)]
        [DataRow(0x1F1FFu)]
        public void Classify_RegionalIndicators_ReturnsEmoji(uint codePoint)
        {
            Assert.AreEqual(UnicodeScript.Emoji, UnicodeScriptClassifier.OfCodePoint(codePoint));
        }

        #endregion

        #region Symbol fallback

        [TestMethod]
        [DataRow(0x2190u, "Noto Sans Math")]   // ← Arrows
        [DataRow(0x25A0u, "Noto Sans Math")]   // ■ Geometric Shapes
        [DataRow(0x2500u, "Noto Sans Math")]   // ─ Box Drawing
        [DataRow(0x2713u, "Noto Sans Math")]   // ✓ Dingbats, text form only in Math
        [DataRow(0x2600u, "Noto Emoji")]       // ☀ Miscellaneous Symbols
        [DataRow(0x2714u, "Noto Emoji")]       // ✔ Dingbats
        [DataRow(0x2B50u, "Noto Emoji")]       // ⭐ in both, Noto Emoji is asked first
        public void TryGetGlyphFont_SymbolMissingFromPrimary_ComesFromBundledFont(uint codePoint, string expectedFamily)
        {
            var provider = new DefaultFontProvider(TestFolderEngine, _roboto);

            Assert.IsFalse(_roboto.CmapTable.TryGetGlyphId(codePoint, out _), "Test assumes Roboto lacks the symbol");
            Assert.IsTrue(provider.TryGetGlyphFont(codePoint, out var font, out var glyphId));
            Assert.AreNotEqual((ushort)0, glyphId);
            Assert.AreEqual(expectedFamily, font.GetEnglishFontFamilyName());
        }

        [TestMethod]
        public void TryGetGlyphFont_SymbolInPrimary_StaysInPrimary()
        {
            // '©' is in Latin-1, but the point is that a glyph the primary font has is never rerouted.
            var provider = new DefaultFontProvider(TestFolderEngine, _roboto);

            Assert.IsTrue(provider.TryGetGlyphFont(0x00A9, out var font, out _));
            Assert.AreSame(_roboto, font);
        }

        [TestMethod]
        public void Shape_SymbolsBetweenLetters_NoNotdef()
        {
            var text = "a←b☀c■d✔e";
            var shaped = _shaper.Shape(text, ShapingOptions.Default);

            AssertNoNotdef(shaped);
            AssertCoversTextInOrder(text, shaped);
        }

        [TestMethod]
        public void Shape_BoxDrawingFrame_ComesFromChainFontWhenInstalled()
        {
            // Noto Math has ─ but not │, so with the bundled fonts first a frame would mix fonts.
            // Box drawing asks the Symbol chain first, so the whole frame comes from its font.
            var provider = new DefaultFontProvider(CreateEngineWithSymbolChain("BIZ UDGothic"), _roboto);
            var shaper = new TextShaper(provider);

            var text = "┌─┐│└┘";   // ┌─┐│└┘
            var shaped = shaper.Shape(text, ShapingOptions.Default);

            AssertNoNotdef(shaped);
            var fonts = shaper.GetUsedFonts().ToList();
            foreach (var g in shaped.Glyphs)
            {
                Assert.AreEqual("BIZ UDGothic", fonts[g.FontId].GetEnglishFontFamilyName(), Describe(shaped));
            }
        }

        [TestMethod]
        [DataRow(0x2588u, "Noto Sans Math")]   // █ Block Elements, missing from the chain font
        [DataRow(0x2190u, "Noto Sans Math")]   // ← other symbols still prefer the bundled fonts
        [DataRow(0x2600u, "Noto Emoji")]       // ☀
        public void TryGetGlyphFont_SymbolChainInstalled_BundledFontsStillUsed(uint codePoint, string expectedFamily)
        {
            var provider = new DefaultFontProvider(CreateEngineWithSymbolChain("BIZ UDGothic"), _roboto);

            Assert.IsTrue(provider.TryGetGlyphFont(codePoint, out var font, out var glyphId));
            Assert.AreNotEqual((ushort)0, glyphId);
            Assert.AreEqual(expectedFamily, font.GetEnglishFontFamilyName());
        }

        private static OpenTypeFontEngine CreateEngineWithSymbolChain(params string[] chain)
        {
            return new OpenTypeFontEngine(cfg =>
            {
                foreach (var folder in FontFolders)
                    cfg.FontDirectories.Add(folder);
                cfg.SearchSystemDirectories = false;
                cfg.SetScriptFallback(UnicodeScript.Symbol, chain);
            });
        }

        #endregion

        #region Emoji sequences

        [TestMethod]
        [DataRow(FamilyZwj)]
        [DataRow(SwedishFlag)]
        [DataRow(ScotlandFlag)]
        [DataRow(ThumbsUpMediumSkin)]
        public void Shape_EmojiSequence_AllPartsFromEmojiFontAndJoined(string sequence)
        {
            var text = "x" + sequence + "y";
            var shaped = _shaper.Shape(text, ShapingOptions.Default);

            AssertNoNotdef(shaped);
            AssertCoversTextInOrder(text, shaped);

            var glyphs = shaped.Glyphs;
            var fonts = _shaper.GetUsedFonts().ToList();
            Assert.AreEqual(3, glyphs.Length, "The sequence must be joined into one glyph: " + Describe(shaped));
            Assert.AreSame(_roboto, fonts[glyphs[0].FontId]);
            AssertIsNotoEmoji(fonts[glyphs[1].FontId]);
            Assert.AreEqual(sequence.Length, glyphs[1].CharCount);
            Assert.AreSame(_roboto, fonts[glyphs[2].FontId]);
        }

        [TestMethod]
        [DataRow(FamilyZwj)]
        [DataRow(SwedishFlag)]
        [DataRow(RedHeart)]
        [DataRow(ScotlandFlag)]
        public void Shape_Fast_EmojiSequence_AllPartsFromEmojiFont(string sequence)
        {
            // Without GSUB nothing is joined, but no part may fall back to .notdef in Roboto.
            var text = "x" + sequence + "y";
            var shaped = _shaper.Shape(text, ShapingOptions.Fast);

            AssertNoNotdef(shaped);
            AssertCoversTextInOrder(text, shaped);

            var fonts = _shaper.GetUsedFonts().ToList();
            foreach (var g in shaped.Glyphs.Skip(1).Take(shaped.Glyphs.Length - 2))
            {
                AssertIsNotoEmoji(fonts[g.FontId], "Every part of the sequence must come from Noto Emoji: " + Describe(shaped));
            }
        }

        [TestMethod]
        public void Shape_RedHeartWithBaseMissingFromPrimary_BothPartsFromEmojiFont()
        {
            // Roboto lacks U+2764, so the heart comes from Noto Emoji and FE0F follows it there.
            // Noto Emoji does not join the two, but its FE0F glyph has no advance.
            var text = "x" + RedHeart + "y";
            var shaped = _shaper.Shape(text, ShapingOptions.Default);

            AssertNoNotdef(shaped);
            AssertCoversTextInOrder(text, shaped);

            var glyphs = shaped.Glyphs;
            var fonts = _shaper.GetUsedFonts().ToList();
            Assert.AreEqual(4, glyphs.Length, Describe(shaped));
            AssertIsNotoEmoji(fonts[glyphs[1].FontId]);
            AssertIsNotoEmoji(fonts[glyphs[2].FontId]);
            Assert.AreEqual((short)0, glyphs[2].XAdvance, "FE0F must not add width");
        }

        [TestMethod]
        public void Shape_KeycapWithBaseInPrimary_BaseStaysInPrimary()
        {
            // The primary font has '1', so the digit stays there. FE0F cannot be shown by Roboto
            // and is folded into the digit; the keycap comes from the emoji font.
            var text = "x" + KeycapOne + "y";
            var shaped = _shaper.Shape(text, ShapingOptions.Default);

            AssertNoNotdef(shaped);
            AssertCoversTextInOrder(text, shaped);

            var glyphs = shaped.Glyphs;
            var fonts = _shaper.GetUsedFonts().ToList();
            Assert.AreEqual(4, glyphs.Length, Describe(shaped));
            Assert.AreSame(_roboto, fonts[glyphs[1].FontId]);
            Assert.AreEqual((byte)2, glyphs[1].CharCount, "FE0F must be folded into the digit");
            AssertIsNotoEmoji(fonts[glyphs[2].FontId]);
            Assert.AreEqual((ushort)3, glyphs[2].ClusterIndex);
        }

        [TestMethod]
        public void Shape_ZwjBetweenLettersInPrimary_IsFoldedNotNotdef()
        {
            var text = "a‍b";
            var shaped = _shaper.Shape(text, ShapingOptions.Default);

            AssertNoNotdef(shaped);
            AssertCoversTextInOrder(text, shaped);
            Assert.AreEqual(2, shaped.Glyphs.Length);
            Assert.AreEqual((byte)2, shaped.Glyphs[0].CharCount);
            Assert.AreEqual(0, shaped.Glyphs.Count(g => g.FontId != 0), "No fallback font may be used for an invisible joiner");
        }

        [TestMethod]
        public void Shape_FoldedVariationSelector_KeepsAdvanceOfBase()
        {
            var plain = _shaper.Shape("1", ShapingOptions.Default).Glyphs[0];
            var withSelector = _shaper.Shape("1️", ShapingOptions.Default).Glyphs;

            Assert.AreEqual(1, withSelector.Length);
            Assert.AreEqual(plain.GlyphId, withSelector[0].GlyphId);
            Assert.AreEqual(plain.XAdvance, withSelector[0].XAdvance);
        }

        [TestMethod]
        public void Shape_CustomProviderWithoutEmojiLookup_ZwjFollowsBaseFont()
        {
            // A provider that does not offer the emoji lookup still gets a ZWJ sequence right,
            // because the joiner is looked up in the font of the preceding emoji.
            var provider = new CustomFontProvider(_roboto);
            provider.AddFallback(_notoEmoji);
            var shaper = new TextShaper(provider);

            var text = "x" + FamilyZwj + "y";
            var shaped = shaper.Shape(text, ShapingOptions.Default);

            AssertNoNotdef(shaped);
            AssertCoversTextInOrder(text, shaped);
            Assert.AreEqual(3, shaped.Glyphs.Length, Describe(shaped));
        }

        [TestMethod]
        public void ShapeLight_EmojiSequence_SameClustersAsShape()
        {
            var text = "a" + FamilyZwj + "b" + KeycapOne + "c" + SwedishFlag;

            var full = _shaper.Shape(text, ShapingOptions.Default).Glyphs
                .Select(g => (g.ClusterIndex, g.CharCount, g.FontId)).ToList();
            var light = _shaper.ShapeLight(text, ShapingOptions.Default).Glyphs
                .Select(g => (g.ClusterIndex, g.CharCount, g.FontId)).ToList();

            CollectionAssert.AreEqual(full, light);
        }

        #endregion

        #region Vertical

        [TestMethod]
        [DataRow(FamilyZwj)]
        [DataRow(SwedishFlag)]
        [DataRow(RedHeart)]
        [DataRow(ScotlandFlag)]
        [DataRow(ThumbsUpMediumSkin)]
        public void ShapeVertical_EmojiSequence_AllPartsFromEmojiFont(string sequence)
        {
            // The vertical pipeline has no GSUB, so nothing is joined, but every part must reach
            // the emoji font instead of becoming .notdef in Roboto.
            var text = "x" + sequence + "y";
            var shaped = _shaper.ShapeVertical(text);
            var fonts = _shaper.GetUsedFonts().ToList();
            var glyphs = shaped.Glyphs;
            var description = DescribeVertical(glyphs);

            Assert.IsFalse(glyphs.Any(g => g.GlyphId == 0), "No glyph may be .notdef: " + description);
            AssertCoversTextInOrder(text, glyphs.Select(g => (g.ClusterIndex, g.CharCount)), description);
            Assert.AreEqual(0, glyphs[0].FontId);
            Assert.AreEqual(0, glyphs[glyphs.Length - 1].FontId);
            foreach (var g in glyphs.Skip(1).Take(glyphs.Length - 2))
            {
                AssertIsNotoEmoji(fonts[g.FontId], "Every part of the sequence must come from Noto Emoji: " + description);
            }
        }

        [TestMethod]
        public void ShapeVertical_KeycapWithBaseInPrimary_SelectorFoldedIntoDigit()
        {
            var text = "x" + KeycapOne + "y";
            var shaped = _shaper.ShapeVertical(text);
            var fonts = _shaper.GetUsedFonts().ToList();
            var glyphs = shaped.Glyphs;
            var description = DescribeVertical(glyphs);

            Assert.IsFalse(glyphs.Any(g => g.GlyphId == 0), "No glyph may be .notdef: " + description);
            AssertCoversTextInOrder(text, glyphs.Select(g => (g.ClusterIndex, g.CharCount)), description);
            Assert.AreEqual(4, glyphs.Length, description);
            Assert.AreEqual(0, glyphs[1].FontId, "The digit stays in the primary font");
            Assert.AreEqual((byte)2, glyphs[1].CharCount, "FE0F must be folded into the digit");
            AssertIsNotoEmoji(fonts[glyphs[2].FontId]);
        }

        [TestMethod]
        public void ShapeVertical_ZwjBetweenLettersInPrimary_IsFolded()
        {
            var glyphs = _shaper.ShapeVertical("a‍b").Glyphs;

            Assert.AreEqual(2, glyphs.Length, DescribeVertical(glyphs));
            Assert.AreEqual((byte)2, glyphs[0].CharCount);
            Assert.IsFalse(glyphs.Any(g => g.GlyphId == 0 || g.FontId != 0));
        }

        [TestMethod]
        [DataRow("Hello, world!")]
        [DataRow("Привет мир")]
        [DataRow("Åsa Öberg, 1 234,50 kr")]
        public void ShapeVertical_PlainText_SameAsPrimaryOnlyProvider(string text)
        {
            var reference = new TextShaper(new CustomFontProvider(_roboto));

            var expected = reference.ShapeVertical(text).Glyphs
                .Select(g => (g.GlyphId, g.YAdvance, g.ClusterIndex, g.CharCount)).ToList();
            var actual = _shaper.ShapeVertical(text).Glyphs
                .Select(g => (g.GlyphId, g.YAdvance, g.ClusterIndex, g.CharCount)).ToList();

            CollectionAssert.AreEqual(expected, actual);
        }

        private static string DescribeVertical(IEnumerable<VerticalShapedGlyph> glyphs)
        {
            return string.Join(" ", glyphs.Select(g => "[" + g.GlyphId + " c" + g.ClusterIndex + " n" + g.CharCount + " f" + g.FontId + "]"));
        }

        #endregion

        #region Plain text is unchanged

        [TestMethod]
        [DataRow("Hello, world!")]
        [DataRow("office fifty fluffy")]
        [DataRow("Åsa Öberg, 1 234,50 kr")]
        [DataRow("Привет мир, Γειά σου")]
        [DataRow("The quick brown fox jumps over the lazy dog. 0123456789")]
        public void Shape_PlainText_SameAsPrimaryOnlyProvider(string text)
        {
            // A provider with no fallbacks at all is the reference: text the primary font covers
            // must shape exactly as before, whatever the default provider and the cluster handling
            // could add.
            var reference = new TextShaper(new CustomFontProvider(_roboto));

            foreach (var options in new[] { ShapingOptions.Default, ShapingOptions.Fast })
            {
                var expected = reference.Shape(text, options).Glyphs
                    .Select(g => (g.GlyphId, g.XAdvance, g.XOffset, g.YOffset, g.ClusterIndex, g.CharCount, g.FontId)).ToList();
                var actual = _shaper.Shape(text, options).Glyphs
                    .Select(g => (g.GlyphId, g.XAdvance, g.XOffset, g.YOffset, g.ClusterIndex, g.CharCount, g.FontId)).ToList();

                CollectionAssert.AreEqual(expected, actual);
            }
        }

        #endregion

        #region Helpers

        private static void AssertIsNotoEmoji(OpenTypeFont font, string message = null)
        {
            // The provider loads its own bundled copy, so the family name is compared, not the instance.
            Assert.AreEqual("Noto Emoji", font.GetEnglishFontFamilyName(), message);
        }

        private static void AssertNoNotdef(ShapedText shaped)
        {
            Assert.IsFalse(shaped.Glyphs.Any(g => g.GlyphId == 0), "No glyph may be .notdef: " + Describe(shaped));
        }

        private static void AssertCoversTextInOrder(string text, IEnumerable<(ushort ClusterIndex, byte CharCount)> glyphs, string description)
        {
            int expected = 0;
            foreach (var g in glyphs)
            {
                Assert.AreEqual(expected, (int)g.ClusterIndex, "Glyphs out of text order: " + description);
                expected += g.CharCount;
            }
            Assert.AreEqual(text.Length, expected, "The glyphs' CharCount must add up to the text length: " + description);
        }

        private static void AssertCoversTextInOrder(string text, ShapedText shaped)
        {
            int expected = 0;
            foreach (var g in shaped.Glyphs)
            {
                if (g.CharCount == 0)
                    continue;
                Assert.AreEqual(expected, (int)g.ClusterIndex, "Glyphs out of text order: " + Describe(shaped));
                expected += g.CharCount;
            }
            Assert.AreEqual(text.Length, expected, "The glyphs' CharCount must add up to the text length: " + Describe(shaped));
        }

        private static string Describe(ShapedText shaped)
        {
            return string.Join(" ", shaped.Glyphs.Select(g => "[" + g.GlyphId + " c" + g.ClusterIndex + " n" + g.CharCount + " f" + g.FontId + "]"));
        }

        #endregion
    }
}
