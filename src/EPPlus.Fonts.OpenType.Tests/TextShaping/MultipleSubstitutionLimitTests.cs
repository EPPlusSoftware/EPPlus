/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Tests for the Multiple Substitution sequence limit
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Coverage;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Lookups;
using EPPlus.Fonts.OpenType.Tables.Common.Layout.Scripts;
using EPPlus.Fonts.OpenType.Tables.Gsub.Data.Lookups;
using EPPlus.Fonts.OpenType.TextShaping;
using EPPlus.Fonts.OpenType.TextShaping.Substitutions;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml.Interfaces.Fonts;
using System.Collections.Generic;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tests.TextShaping
{
    /// <summary>
    /// Tests that shaping ignores Multiple Substitution sequences longer than
    /// MultipleSubstitutionProcessor.MaxSequenceLength, so one character cannot expand into up to
    /// 65535 glyphs. The substitution ('X' to a sequence of 'A' glyphs) is injected into Roboto's
    /// latn-reachable "liga" feature, the same way as in MultipleSubstitutionShapingTests.
    /// </summary>
    [TestClass]
    public class MultipleSubstitutionLimitTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private OpenTypeFont LoadFontWithSequence(int sequenceLength, out ushort glyphIdX, out ushort glyphIdA)
        {
            var font = TestFolderEngine.LoadFont("Roboto", FontSubFamily.Regular, true);
            Assert.IsTrue(font.CmapTable.TryGetGlyphId('X', out glyphIdX));
            Assert.IsTrue(font.CmapTable.TryGetGlyphId('A', out glyphIdA));

            var multiSubst = new MultipleSubstSubTable
            {
                SubtableFormat = 1,
                Coverage = CoverageTableFormat2.CreateCoverageFormat2(new List<ushort> { glyphIdX }),
                Sequences = new List<ushort[]> { Enumerable.Repeat(glyphIdA, sequenceLength).ToArray() }
            };
            int lookupIndex = font.GsubTable.LookupList.Lookups.Count;
            font.GsubTable.LookupList.Lookups.Add(new LookupTable
            {
                LookupType = 2,
                SubTables = new List<FontTableElement> { multiSubst }
            });

            var activeIndices = ScriptFeatureResolver.GetActiveFeatureIndices(font.GsubTable.ScriptList, "latn", null);
            Assert.IsNotNull(activeIndices);
            var records = font.GsubTable.FeatureList.FeatureRecords;
            int ligaIndex = Enumerable.Range(0, records.Count)
                .First(i => records[i].FeatureTag.Value == "liga" && activeIndices.Contains(i));
            var featureTable = records[ligaIndex].FeatureTable;
            featureTable.LookupListIndices = (featureTable.LookupListIndices ?? new ushort[0])
                .Concat(new[] { (ushort)lookupIndex }).ToArray();
            featureTable.LookupCount = (ushort)featureTable.LookupListIndices.Length;

            return font;
        }

        [TestMethod]
        [Timeout(5000)]
        public void Shape_SequenceLongerThanLimit_GlyphNotExpanded()
        {
            var font = LoadFontWithSequence(65535, out ushort glyphIdX, out _);
            var shaper = new TextShaper(TestFolderEngine, font);

            var shaped = shaper.Shape(new string('X', 100));

            Assert.AreEqual(100, shaped.Glyphs.Length, "A sequence over the limit must not be applied.");
            Assert.IsTrue(shaped.Glyphs.All(g => g.GlyphId == glyphIdX));
        }

        [TestMethod]
        [Timeout(5000)]
        public void Shape_SequenceAtLimit_IsExpanded()
        {
            int limit = MultipleSubstitutionProcessor.MaxSequenceLength;
            var font = LoadFontWithSequence(limit, out _, out ushort glyphIdA);
            var shaper = new TextShaper(TestFolderEngine, font);

            var shaped = shaper.Shape("X");

            Assert.AreEqual(limit, shaped.Glyphs.Length, "A sequence at the limit must still be applied.");
            Assert.IsTrue(shaped.Glyphs.All(g => g.GlyphId == glyphIdA));
        }
    }
}
