/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/07/2026         EPPlus Software AB           Glyph order of text mixing primary and fallback fonts
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Coverage;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Features;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Lookups;
using EPPlus.Fonts.OpenType.Tables.Gsub;
using EPPlus.Fonts.OpenType.Tables.Gsub.Data.Lookups;
using EPPlus.Fonts.OpenType.TextShaping;
using EPPlus.Fonts.OpenType.TextShaping.Contextual;
using EPPlus.Fonts.OpenType.TextShaping.Ligatures;
using EPPlus.Fonts.OpenType.TextShaping.Substitutions;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml.Interfaces.Fonts;
using System.Collections.Generic;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tests.FallbackFonts
{
    /// <summary>
    /// Text where primary font glyphs (Roboto) and fallback glyphs (Noto Emoji) are interleaved.
    /// GSUB must keep the glyphs in text order, substitute each font's run on its own, and never
    /// form a ligature across a run of another font.
    /// </summary>
    [TestClass]
    public class MixedFontGlyphOrderTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private OpenTypeFont _roboto = null!;
        private TextShaper _shaper = null!;

        [TestInitialize]
        public void TestSetup()
        {
            _roboto = TestFolderEngine.LoadFont("Roboto", FontSubFamily.Regular);
            _shaper = new TextShaper(TestFolderEngine, _roboto);
        }

        #region Text order and font ids

        [TestMethod]
        [DataRow("x\U0001F600y")]
        [DataRow("f\U0001F600i")]
        [DataRow("fi\U0001F600fi")]
        [DataRow("\U0001F600fi")]
        [DataRow("fi\U0001F600")]
        [DataRow("a\U0001F600b\U0001F600c")]
        [DataRow("office \U0001F600 offline")]
        public void Shape_Default_GlyphsCoverTextInOrder(string text)
        {
            var shaped = _shaper.Shape(text, ShapingOptions.Default);

            AssertCoversTextInOrder(text, shaped.Glyphs.Select(g => (g.ClusterIndex, g.CharCount)));
            AssertFontIds(text, shaped.Glyphs.Select(g => (g.ClusterIndex, g.FontId)));
        }

        [TestMethod]
        [DataRow("x\U0001F600y")]
        [DataRow("f\U0001F600i")]
        [DataRow("fi\U0001F600fi")]
        [DataRow("\U0001F600fi")]
        [DataRow("fi\U0001F600")]
        [DataRow("a\U0001F600b\U0001F600c")]
        [DataRow("office \U0001F600 offline")]
        public void Shape_Fast_GlyphsCoverTextInOrder(string text)
        {
            var shaped = _shaper.Shape(text, ShapingOptions.Fast);

            AssertCoversTextInOrder(text, shaped.Glyphs.Select(g => (g.ClusterIndex, g.CharCount)));
            AssertFontIds(text, shaped.Glyphs.Select(g => (g.ClusterIndex, g.FontId)));
        }

        [TestMethod]
        [DataRow("x\U0001F600y")]
        [DataRow("f\U0001F600i")]
        [DataRow("fi\U0001F600fi")]
        [DataRow("\U0001F600fi")]
        [DataRow("fi\U0001F600")]
        [DataRow("a\U0001F600b\U0001F600c")]
        [DataRow("office \U0001F600 offline")]
        public void ShapeLight_Default_GlyphsCoverTextInOrder(string text)
        {
            var shaped = _shaper.ShapeLight(text, ShapingOptions.Default);

            AssertCoversTextInOrder(text, shaped.Glyphs.Select(g => (g.ClusterIndex, g.CharCount)));
            AssertFontIds(text, shaped.Glyphs.Select(g => (g.ClusterIndex, g.FontId)));
        }

        [TestMethod]
        [DataRow("x\U0001F600y")]
        [DataRow("a\U0001F600b\U0001F600c")]
        public void Shape_DefaultAndFast_GiveSameOrderWhenNoLigatureForms(string text)
        {
            var defaultGlyphs = _shaper.Shape(text, ShapingOptions.Default).Glyphs
                .Select(g => (g.ClusterIndex, g.CharCount, g.FontId))
                .ToList();
            var fastGlyphs = _shaper.Shape(text, ShapingOptions.Fast).Glyphs
                .Select(g => (g.ClusterIndex, g.CharCount, g.FontId))
                .ToList();

            CollectionAssert.AreEqual(fastGlyphs, defaultGlyphs,
                "Default: " + Describe(defaultGlyphs) + " Fast: " + Describe(fastGlyphs));
        }

        #endregion

        #region Ligatures and fallback runs

        [TestMethod]
        public void Shape_Default_NoLigatureFormsAcrossFallbackRun()
        {
            ushort fGlyph = _shaper.Shape("f").Glyphs[0].GlyphId;
            ushort iGlyph = _shaper.Shape("i").Glyphs[0].GlyphId;

            var shaped = _shaper.Shape("f\U0001F600i", ShapingOptions.Default);

            Assert.AreEqual(3, shaped.Glyphs.Length, "f, emoji and i must stay three glyphs");
            Assert.AreEqual(fGlyph, shaped.Glyphs[0].GlyphId, "First glyph must be the plain f");
            Assert.AreNotEqual((byte)0, shaped.Glyphs[1].FontId, "Second glyph must be the emoji");
            Assert.AreEqual(iGlyph, shaped.Glyphs[2].GlyphId, "Third glyph must be the plain i");
        }

        [TestMethod]
        public void Shape_Default_LigaturesStillFormWithinEachRun()
        {
            var fiAlone = _shaper.Shape("fi").Glyphs;
            Assert.AreEqual(1, fiAlone.Length, "Roboto must form the fi ligature for this test to mean anything");
            ushort fiGlyph = fiAlone[0].GlyphId;

            var shaped = _shaper.Shape("fi\U0001F600fi", ShapingOptions.Default);

            Assert.AreEqual(3, shaped.Glyphs.Length, "Expected fi, emoji, fi");

            Assert.AreEqual(fiGlyph, shaped.Glyphs[0].GlyphId);
            Assert.AreEqual((ushort)0, shaped.Glyphs[0].ClusterIndex);
            Assert.AreEqual((byte)2, shaped.Glyphs[0].CharCount);
            Assert.AreEqual((byte)0, shaped.Glyphs[0].FontId);

            Assert.AreEqual((ushort)2, shaped.Glyphs[1].ClusterIndex);
            Assert.AreNotEqual((byte)0, shaped.Glyphs[1].FontId);

            Assert.AreEqual(fiGlyph, shaped.Glyphs[2].GlyphId);
            Assert.AreEqual((ushort)4, shaped.Glyphs[2].ClusterIndex);
            Assert.AreEqual((byte)2, shaped.Glyphs[2].CharCount);
            Assert.AreEqual((byte)0, shaped.Glyphs[2].FontId);
        }

        [TestMethod]
        public void ExtractCharWidths_Default_EveryCharacterAroundFallbackRunHasWidth()
        {
            const string text = "f\U0001F600i";

            var widths = _shaper.ExtractCharWidths(text, 11f, ShapingOptions.Default);

            Assert.IsTrue(widths[0] > 0, "f must have a width");
            Assert.IsTrue(widths[1] > 0, "The emoji must have a width on its first UTF-16 unit");
            Assert.AreEqual(0d, widths[2], "The low surrogate shares the emoji's width");
            Assert.IsTrue(widths[3] > 0, "i must have a width of its own, not be swallowed by a ligature");
        }

        #endregion

        #region Ligature CharCount and FontId

        [TestMethod]
        public void LigatureProcessor_LigatureCharCount_IsSumOfComponentCharCounts()
        {
            var glyphs = CreateGlyphs(_roboto, "fi", charCounts: new byte[] { 2, 1 }, fontId: 3);

            var options = ShapingOptions.Default;
            new LigatureProcessor(_roboto).ApplyLigaturesInPlace(glyphs, options.GsubFeatures, options.Script, options.Language);

            Assert.AreEqual(1, glyphs.Count, "f and i must form a ligature");
            Assert.AreEqual((byte)3, glyphs[0].CharCount, "Ligature must cover 2 + 1 characters");
            Assert.AreEqual((byte)3, glyphs[0].FontId, "Ligature must keep its components' font");
        }

        [TestMethod]
        public void LigatureProcessor_LigatureCharCount_SaturatesAt255()
        {
            var glyphs = CreateGlyphs(_roboto, "fi", charCounts: new byte[] { 200, 100 }, fontId: 0);

            var options = ShapingOptions.Default;
            new LigatureProcessor(_roboto).ApplyLigaturesInPlace(glyphs, options.GsubFeatures, options.Script, options.Language);

            Assert.AreEqual(1, glyphs.Count, "f and i must form a ligature");
            Assert.AreEqual((byte)255, glyphs[0].CharCount, "200 + 100 must saturate at 255, not wrap around");
        }

        [TestMethod]
        public void ChainingContextual_Ligature_SumsCharCountAndKeepsFontId()
        {
            var processor = CreateSyntheticChainingProcessor();
            var glyphs = new List<ShapedGlyph>
            {
                new ShapedGlyph { GlyphId = SyntheticA, ClusterIndex = 0, CharCount = 2, FontId = 3 },
                new ShapedGlyph { GlyphId = SyntheticB, ClusterIndex = 2, CharCount = 1, FontId = 3 }
            };

            var result = processor.ApplyContextualSubstitutions(glyphs, "liga", null, null);

            Assert.AreEqual(1, result.Count, "The contextual rule must merge A and B into one ligature");
            Assert.AreEqual(SyntheticLigature, result[0].GlyphId);
            Assert.AreEqual((byte)3, result[0].CharCount, "Ligature must cover 2 + 1 characters");
            Assert.AreEqual((byte)3, result[0].FontId, "Ligature must keep its components' font");
        }

        [TestMethod]
        public void ChainingContextual_SingleSubstitution_KeepsFontId()
        {
            var processor = CreateSyntheticChainingProcessor();
            var glyphs = new List<ShapedGlyph>
            {
                new ShapedGlyph { GlyphId = SyntheticC, ClusterIndex = 0, CharCount = 1, FontId = 3 }
            };

            var result = processor.ApplyContextualSubstitutions(glyphs, "liga", null, null);

            Assert.AreEqual(SyntheticSubstitute, result[0].GlyphId, "The contextual rule must substitute C");
            Assert.AreEqual((byte)1, result[0].CharCount);
            Assert.AreEqual((byte)3, result[0].FontId, "The substituted glyph must keep the original glyph's font");
        }

        #endregion

        #region Helpers

        private const ushort SyntheticA = 5;
        private const ushort SyntheticB = 6;
        private const ushort SyntheticC = 7;
        private const ushort SyntheticLigature = 8;
        private const ushort SyntheticSubstitute = 9;

        /// <summary>
        /// A ChainingContextualProcessor over a font whose GSUB is replaced by one "liga" feature
        /// with two Type 6 rules: A B -> nested Type 4 ligature (A+B -> Ligature), and C -> nested
        /// Type 1 (C -> Substitute). No ScriptList, so nothing is filtered by script.
        /// </summary>
        private static ChainingContextualProcessor CreateSyntheticChainingProcessor()
        {
            var font = TestFolderEngine.LoadFont("BIZUDGothic", FontSubFamily.Regular, ignoreCache: true);
            Assert.IsNotNull(font, "BIZUDGothic must be present in the test font folder");

            var ligature = new LigatureSubstSubTable
            {
                Coverage = new CoverageTableFormat1 { GlyphArray = new ushort[] { SyntheticA } },
                LigatureSets = new Dictionary<ushort, LigatureSetTable>
                {
                    [SyntheticA] = new LigatureSetTable
                    {
                        Ligatures = new List<LigatureTable>
                        {
                            new LigatureTable { LigatureGlyph = SyntheticLigature, Components = new ushort[] { SyntheticB } }
                        }
                    }
                }
            };

            var single = new SingleSubstSubTableFormat2
            {
                Coverage = new CoverageTableFormat1 { GlyphArray = new ushort[] { SyntheticC } },
                SubstituteGlyphIDs = new ushort[] { SyntheticSubstitute }
            };

            var ligatureRule = new ChainingContextualSubstFormat3
            {
                InputCoverages = new List<CoverageTable>
                {
                    new CoverageTableFormat1 { GlyphArray = new ushort[] { SyntheticA } },
                    new CoverageTableFormat1 { GlyphArray = new ushort[] { SyntheticB } }
                },
                SubstLookupRecords = new List<SubstLookupRecord>
                {
                    new SubstLookupRecord { SequenceIndex = 0, LookupListIndex = 1 }
                }
            };

            var singleRule = new ChainingContextualSubstFormat3
            {
                InputCoverages = new List<CoverageTable>
                {
                    new CoverageTableFormat1 { GlyphArray = new ushort[] { SyntheticC } }
                },
                SubstLookupRecords = new List<SubstLookupRecord>
                {
                    new SubstLookupRecord { SequenceIndex = 0, LookupListIndex = 2 }
                }
            };

            font.AddOrReplaceTable(new GsubTable
            {
                FeatureList = new FeatureListTable
                {
                    FeatureRecords = new List<FeatureRecord>
                    {
                        new FeatureRecord
                        {
                            FeatureTag = new Tag("liga"),
                            FeatureTable = new FeatureTable { LookupListIndices = new ushort[] { 0 } }
                        }
                    }
                },
                LookupList = new LookupListTable
                {
                    Lookups = new List<LookupTable>
                    {
                        new LookupTable { LookupType = 6, SubTables = new List<FontTableElement> { ligatureRule, singleRule } },
                        new LookupTable { LookupType = 4, SubTables = new List<FontTableElement> { ligature } },
                        new LookupTable { LookupType = 1, SubTables = new List<FontTableElement> { single } }
                    }
                }
            });

            return new ChainingContextualProcessor(
                font,
                new SingleSubstitutionProcessor(font),
                new LigatureProcessor(font));
        }

        /// <summary>
        /// Every glyph that consumes characters must start where the previous one ended, so the
        /// glyphs read the text from left to right. A glyph with CharCount 0 continues the
        /// previous glyph's cluster. Together the glyphs must cover the whole text.
        /// </summary>
        private static void AssertCoversTextInOrder(string text, IEnumerable<(ushort ClusterIndex, byte CharCount)> glyphs)
        {
            var list = glyphs.ToList();
            int position = 0;
            int previousCluster = -1;

            for (int i = 0; i < list.Count; i++)
            {
                var g = list[i];
                if (g.CharCount == 0)
                {
                    Assert.AreEqual(previousCluster, (int)g.ClusterIndex,
                        "Glyph " + i + " continues a cluster and must share the previous glyph's ClusterIndex. Glyphs: " + Describe(list));
                    continue;
                }

                Assert.AreEqual(position, (int)g.ClusterIndex,
                    "Glyph " + i + " is out of text order. Glyphs: " + Describe(list));

                previousCluster = g.ClusterIndex;
                position += g.CharCount;
            }

            Assert.AreEqual(text.Length, position,
                "The glyphs' CharCount must add up to the text length. Glyphs: " + Describe(list));
        }

        /// <summary>
        /// Emoji (surrogate pairs in these texts) must come from one fallback font, every other
        /// character from the primary font.
        /// </summary>
        private void AssertFontIds(string text, IEnumerable<(ushort ClusterIndex, byte FontId)> glyphs)
        {
            var usedFonts = _shaper.GetUsedFonts().ToList();
            byte? emojiFontId = null;

            foreach (var g in glyphs)
            {
                bool isEmoji = char.IsHighSurrogate(text[g.ClusterIndex]);
                if (!isEmoji)
                {
                    Assert.AreEqual((byte)0, g.FontId,
                        "Character at " + g.ClusterIndex + " must come from the primary font");
                    continue;
                }

                Assert.AreNotEqual((byte)0, g.FontId,
                    "Emoji at " + g.ClusterIndex + " must come from a fallback font");
                Assert.AreNotSame(_roboto, usedFonts[g.FontId]);

                if (emojiFontId == null)
                    emojiFontId = g.FontId;
                else
                    Assert.AreEqual(emojiFontId.Value, g.FontId, "All emoji must come from the same fallback font");
            }
        }

        private static List<ShapedGlyph> CreateGlyphs(OpenTypeFont font, string text, byte[] charCounts, byte fontId)
        {
            var glyphs = new List<ShapedGlyph>();
            ushort cluster = 0;

            for (int i = 0; i < text.Length; i++)
            {
                Assert.IsTrue(font.CmapTable.TryGetGlyphId(text[i], out ushort glyphId) && glyphId != 0,
                    "Font has no glyph for '" + text[i] + "'");

                short advance = (short)font.HmtxTable.GetAdvanceWidth(glyphId);
                glyphs.Add(new ShapedGlyph
                {
                    GlyphId = glyphId,
                    BaseAdvance = advance,
                    XAdvance = advance,
                    ClusterIndex = cluster,
                    CharCount = charCounts[i],
                    FontId = fontId
                });
                cluster += charCounts[i];
            }

            return glyphs;
        }

        private static string Describe<T>(IEnumerable<T> glyphs)
        {
            return string.Join(" ", glyphs.Select(g => g!.ToString()));
        }

        #endregion
    }
}
