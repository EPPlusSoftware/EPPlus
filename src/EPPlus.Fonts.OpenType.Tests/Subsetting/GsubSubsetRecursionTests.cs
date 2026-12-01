/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Tests for GSUB discovery with chaining lookups
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tests.Helpers;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.IO;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tests.Subsetting
{
    /// <summary>
    /// Tests GSUB glyph discovery during subsetting with chaining contextual lookups (type 6).
    /// The fonts are Roboto-Regular.ttf with the GSUB table contents replaced by hand-built lookups.
    /// </summary>
    [TestClass]
    public class GsubSubsetRecursionTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private static void WriteUInt16(byte[] b, int pos, int v)
        {
            b[pos] = (byte)(v >> 8);
            b[pos + 1] = (byte)v;
        }

        private static ushort GlyphOf(OpenTypeFont font, char c)
        {
            Assert.IsTrue(font.CmapTable.TryGetGlyphId(c, out ushort gid), "No glyph for '" + c + "'");
            return gid;
        }

        /// <summary>
        /// Clears Roboto's GSUB table and writes the header (version 1.0, no ScriptList or FeatureList,
        /// LookupList at offset 10). Returns the font bytes and the absolute GSUB offset.
        /// </summary>
        private static byte[] PrepareGsub(out int gsub, out OpenTypeFont original)
        {
            var bytes = File.ReadAllBytes(Path.Combine(FontFolder, "Roboto-Regular.ttf"));
            original = new OpenTypeFont((byte[])bytes.Clone());
            FontTestHelper.FindTableInDirectory(bytes, "GSUB", out gsub, out int gsubLength);
            Array.Clear(bytes, gsub, gsubLength);

            WriteUInt16(bytes, gsub + 0, 1);    // MajorVersion
            WriteUInt16(bytes, gsub + 2, 0);    // MinorVersion
            WriteUInt16(bytes, gsub + 8, 10);   // LookupList offset
            return bytes;
        }

        /// <summary>
        /// Writes a ChainingContextSubstFormat3 subtable with one input coverage (format 1) and one
        /// SubstLookupRecord. Returns the number of bytes written.
        /// </summary>
        private static int WriteChainingSubtable(byte[] b, int pos, ushort[] coverageGlyphs, int referencedLookup)
        {
            WriteUInt16(b, pos + 0, 3);         // SubstFormat
            WriteUInt16(b, pos + 2, 0);         // BacktrackGlyphCount
            WriteUInt16(b, pos + 4, 1);         // InputGlyphCount
            WriteUInt16(b, pos + 6, 16);        // InputCoverage offset
            WriteUInt16(b, pos + 8, 0);         // LookaheadGlyphCount
            WriteUInt16(b, pos + 10, 1);        // SubstCount
            WriteUInt16(b, pos + 12, 0);        // SequenceIndex
            WriteUInt16(b, pos + 14, referencedLookup);
            WriteUInt16(b, pos + 16, 1);        // Coverage format 1
            WriteUInt16(b, pos + 18, coverageGlyphs.Length);
            for (int i = 0; i < coverageGlyphs.Length; i++)
                WriteUInt16(b, pos + 20 + 2 * i, coverageGlyphs[i]);
            return 20 + 2 * coverageGlyphs.Length;
        }

        [TestMethod]
        [Timeout(5000)]
        public void CreateSubset_SelfReferencingChainingLookup_Completes()
        {
            var bytes = PrepareGsub(out int gsub, out var original);
            ushort space = GlyphOf(original, ' ');
            ushort a = GlyphOf(original, 'a');

            // LookupList at 10: one lookup at offset 4 -> absolute 14
            WriteUInt16(bytes, gsub + 10, 1);
            WriteUInt16(bytes, gsub + 12, 4);
            // Lookup 0 at 14: type 6, one subtable at offset 8 -> absolute 22, which references lookup 0
            WriteUInt16(bytes, gsub + 14, 6);
            WriteUInt16(bytes, gsub + 18, 1);
            WriteUInt16(bytes, gsub + 20, 8);
            WriteChainingSubtable(bytes, gsub + 22, new[] { space, a }.OrderBy(g => g).ToArray(), 0);

            var font = new OpenTypeFont(bytes);
            var subset = font.CreateSubset("a");

            Assert.IsNotNull(subset);
            Assert.IsTrue(subset.CmapTable.TryGetGlyphId('a', out _));
        }

        [TestMethod]
        [Timeout(5000)]
        public void CreateSubset_ChainingLookupReferencingSingleSubst_IncludesSubstitute()
        {
            var bytes = PrepareGsub(out int gsub, out var original);
            ushort a = GlyphOf(original, 'a');
            ushort b = GlyphOf(original, 'b');

            // LookupList at 10: two lookups, at offsets 6 (absolute 16) and 36 (absolute 46)
            WriteUInt16(bytes, gsub + 10, 2);
            WriteUInt16(bytes, gsub + 12, 6);
            WriteUInt16(bytes, gsub + 14, 36);

            // Lookup 0 at 16: type 6, one subtable at offset 8 -> absolute 24, which references lookup 1
            WriteUInt16(bytes, gsub + 16, 6);
            WriteUInt16(bytes, gsub + 20, 1);
            WriteUInt16(bytes, gsub + 22, 8);
            int written = WriteChainingSubtable(bytes, gsub + 24, new[] { a }, 1);
            Assert.AreEqual(22, written);   // ends at 46, where lookup 1 starts

            // Lookup 1 at 46: type 1, one subtable at offset 8 -> absolute 54
            WriteUInt16(bytes, gsub + 46, 1);
            WriteUInt16(bytes, gsub + 50, 1);
            WriteUInt16(bytes, gsub + 52, 8);
            // SingleSubst format 2 at 54: 'a' -> 'b', coverage at offset 8 -> absolute 62
            WriteUInt16(bytes, gsub + 54, 2);
            WriteUInt16(bytes, gsub + 56, 8);
            WriteUInt16(bytes, gsub + 58, 1);
            WriteUInt16(bytes, gsub + 60, b);
            WriteUInt16(bytes, gsub + 62, 1);
            WriteUInt16(bytes, gsub + 64, 1);
            WriteUInt16(bytes, gsub + 66, a);

            var font = new OpenTypeFont(bytes);
            var subset = font.CreateSubset("a");

            // The subset has no cmap entry for 'b' (it is not in the text), so look for its outline.
            var originalB = original.GlyfTable.GetGlyph(b).SimpleData;
            bool hasB = subset.GlyfTable.Glyphs.Any(g => g?.SimpleData != null &&
                g.SimpleData.XBytes.SequenceEqual(originalB.XBytes) &&
                g.SimpleData.YBytes.SequenceEqual(originalB.YBytes));
            Assert.IsTrue(hasB, "The glyph reached through the chaining lookup must be in the subset.");
        }
    }
}
