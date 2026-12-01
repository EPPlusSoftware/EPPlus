/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Tests for subsetting class-based pair kerning
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Gpos;
using EPPlus.Fonts.OpenType.Tables.Gpos.Data.Lookups.LookupType2;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.IO;
using System.Linq;
using System.Text;

namespace EPPlus.Fonts.OpenType.Tests.Subsetting
{
    /// <summary>
    /// Tests that class-based pair kerning (GPOS PairPos format 2) is kept as format 2 when a font
    /// is subset: only the classes used by the subset remain, every glyph pair keeps the adjustment
    /// it has in the original font (also pairs of the same glyph), the result survives serialization
    /// and the work does not grow with the subset size squared.
    /// </summary>
    [TestClass]
    public class PairPosFormat2SubsettingTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private static OpenTypeFont LoadTestFont(string fileName)
        {
            return new OpenTypeFont(File.ReadAllBytes(Path.Combine(FontFolder, fileName)));
        }

        /// <summary>
        /// The XAdvance adjustments a shaper gets for the pair: for every pair positioning lookup,
        /// the first subtable that matches applies.
        /// </summary>
        private static (int first, int second) Kerning(GposTable gpos, ushort a, ushort b)
        {
            int first = 0, second = 0;
            foreach (var lookup in gpos.LookupList.Lookups)
            {
                foreach (var subtable in lookup.SubTables)
                {
                    if (subtable is PairPosSubTable pairPos && pairPos.TryGetPairAdjustment(a, b, out var value1, out var value2))
                    {
                        first += value1?.XAdvance ?? 0;
                        second += value2?.XAdvance ?? 0;
                        break;
                    }
                }
            }
            return (first, second);
        }

        /// <summary>Asserts that every glyph pair of the subset has the same kerning as in the original.</summary>
        private static void AssertSameKerning(OpenTypeFont original, OpenTypeFont subset, GposTable subsetGpos)
        {
            var map = subset.SubsetGlyphMapping;
            int compared = 0;
            foreach (var a in map.Keys)
            {
                foreach (var b in map.Keys)
                {
                    var expected = Kerning(original.GposTable, a, b);
                    var actual = Kerning(subsetGpos, map[a], map[b]);
                    if (expected != actual)
                        Assert.Fail($"Pair {a}-{b}: expected {expected}, got {actual}.");
                    compared++;
                }
            }
            Assert.IsTrue(compared > 0);
        }

        private static string CharRange(params (int first, int last)[] ranges)
        {
            var sb = new StringBuilder();
            foreach (var (first, last) in ranges)
                for (int c = first; c <= last; c++)
                    sb.Append((char)c);
            return sb.ToString();
        }

        [TestMethod]
        [Timeout(10000)]
        public void Subset_ClassKerning_KeptAsFormat2WithSameAdjustments()
        {
            var font = LoadTestFont("Roboto-Regular.ttf");

            var subset = font.CreateSubset("Hello World AVATAR Toyota WAVE".ToCharArray());

            Assert.IsTrue(subset.GposTable.LookupList.Lookups.SelectMany(l => l.SubTables).Any(s => s is PairPosSubTableFormat2),
                "Class-based kerning must stay format 2 in the subset.");
            AssertSameKerning(font, subset, subset.GposTable);
        }

        [TestMethod]
        [Timeout(10000)]
        public void Subset_ClassKerning_UnusedClassesRemoved()
        {
            var font = LoadTestFont("Roboto-Regular.ttf");
            var original = font.GposTable.LookupList.Lookups.SelectMany(l => l.SubTables).OfType<PairPosSubTableFormat2>().First();

            var subset = font.CreateSubset("To".ToCharArray());
            var subsetTables = subset.GposTable.LookupList.Lookups.SelectMany(l => l.SubTables).OfType<PairPosSubTableFormat2>().ToList();

            Assert.AreEqual(1, subsetTables.Count);
            var table = subsetTables[0];
            // Every glyph has one class, and class 0 is always kept, so the subset cannot use more
            // classes than it has glyphs plus one.
            int glyphCount = subset.SubsetGlyphMapping.Count;
            Assert.IsTrue(table.Class1Count <= glyphCount + 1 && table.Class1Count < original.Class1Count,
                $"Class1Count {table.Class1Count} (original {original.Class1Count}, glyphs {glyphCount})");
            Assert.IsTrue(table.Class2Count <= glyphCount + 1 && table.Class2Count < original.Class2Count,
                $"Class2Count {table.Class2Count} (original {original.Class2Count}, glyphs {glyphCount})");
            Assert.AreEqual(table.Class1Count, table.ClassMatrix.GetLength(0));
            Assert.AreEqual(table.Class2Count, table.ClassMatrix.GetLength(1));
            AssertSameKerning(font, subset, subset.GposTable);
        }

        [TestMethod]
        [Timeout(10000)]
        public void Subset_ClassKerning_SameGlyphPairKept()
        {
            var font = LoadTestFont("Roboto-Regular.ttf");
            Assert.IsTrue(font.CmapTable.TryGetGlyphId('T', out ushort t));
            var expected = Kerning(font.GposTable, t, t);
            Assert.AreNotEqual((0, 0), expected, "Roboto is expected to kern T followed by T.");

            var subset = font.CreateSubset("TT".ToCharArray());
            ushort newT = subset.SubsetGlyphMapping[t];

            Assert.AreEqual(expected, Kerning(subset.GposTable, newT, newT));
        }

        [TestMethod]
        [Timeout(60000)]
        public void Subset_ClassKerningWithManyGlyphs_RoundTripsWithSameAdjustments()
        {
            // Expanded to glyph pairs, this subset of Oi's class kerning no longer fit the 16-bit offsets
            // of a PairPos subtable and was corrupted when serialized. Kept as format 2 it fits.
            var font = LoadTestFont("Oi-Regular.ttf");
            string text = CharRange((0x20, 0x7E), (0xA0, 0x17F));

            var subset = font.CreateSubset(text.ToCharArray());
            var reparsed = new OpenTypeFont(subset.Serialize());

            AssertSameKerning(font, subset, reparsed.GposTable);
        }

        private static void WriteUInt16(byte[] b, int pos, int v)
        {
            b[pos] = (byte)(v >> 8);
            b[pos + 1] = (byte)v;
        }

        private static void WriteUInt32(byte[] b, int pos, uint v)
        {
            b[pos] = (byte)(v >> 24);
            b[pos + 1] = (byte)(v >> 16);
            b[pos + 2] = (byte)(v >> 8);
            b[pos + 3] = (byte)v;
        }


        /// <summary>
        /// Returns a copy of <paramref name="font"/> whose GPOS is one PairPos format 2 subtable that
        /// covers glyphs 0-65534 with a single class pair (XAdvance -10), appended to the end of the file.
        /// </summary>
        private static byte[] AppendClassKerningForEveryGlyph(byte[] font)
        {
            int gpos = (font.Length + 3) & ~3;
            const int length = 72;
            var bytes = new byte[gpos + length];
            Array.Copy(font, bytes, font.Length);

            int record = GsubTestFontBuilder.RecordPosition(bytes, "GPOS");
            WriteUInt32(bytes, record + 8, (uint)gpos);
            WriteUInt32(bytes, record + 12, length);

            // GPOS header: version 1.0, no ScriptList, FeatureList at 10, LookupList at 24
            WriteUInt16(bytes, gpos, 1);
            WriteUInt16(bytes, gpos + 6, 10);
            WriteUInt16(bytes, gpos + 8, 24);
            // FeatureList (10): one "kern" feature at +8 that uses lookup 0
            WriteUInt16(bytes, gpos + 10, 1);
            Encoding.ASCII.GetBytes("kern").CopyTo(bytes, gpos + 12);
            WriteUInt16(bytes, gpos + 16, 8);
            WriteUInt16(bytes, gpos + 20, 1);                  // Feature (18): no params, one lookup index (0)
            // LookupList (24): one lookup at +4
            WriteUInt16(bytes, gpos + 24, 1);
            WriteUInt16(bytes, gpos + 26, 4);
            // Lookup (28): type 2 (PairPos), one subtable at +8
            WriteUInt16(bytes, gpos + 28, 2);
            WriteUInt16(bytes, gpos + 32, 1);
            WriteUInt16(bytes, gpos + 34, 8);
            // PairPos format 2 (36): coverage +18, ValueFormat1 XAdvance, ClassDef1 +28, ClassDef2 +32, 1x1 classes
            int s = gpos + 36;
            WriteUInt16(bytes, s, 2);
            WriteUInt16(bytes, s + 2, 18);
            WriteUInt16(bytes, s + 4, 0x0004);
            WriteUInt16(bytes, s + 6, 0);
            WriteUInt16(bytes, s + 8, 28);
            WriteUInt16(bytes, s + 10, 32);
            WriteUInt16(bytes, s + 12, 1);
            WriteUInt16(bytes, s + 14, 1);
            WriteUInt16(bytes, s + 16, -10);                   // matrix [0,0]: XAdvance -10
            // Coverage format 2 (s+18): one range 0-65534
            WriteUInt16(bytes, s + 18, 2);
            WriteUInt16(bytes, s + 20, 1);
            WriteUInt16(bytes, s + 22, 0);
            WriteUInt16(bytes, s + 24, 65534);
            WriteUInt16(bytes, s + 26, 0);
            // ClassDef1 and ClassDef2 (s+28, s+32): format 2 without ranges, so every glyph is class 0
            WriteUInt16(bytes, s + 28, 2);
            WriteUInt16(bytes, s + 32, 2);
            return bytes;
        }

        [TestMethod]
        [Timeout(30000)]
        public void Subset_ClassKerningCoveringEveryGlyph_CompletesQuickly()
        {
            // A GSUB substitution pulls all 5130 glyphs of the font into the subset and one class
            // kerning rule covers every glyph. Expanded to glyph pairs that is about 26 million pairs
            // (and grows with the square of the glyph count, up to 65535); kept as format 2 it is a
            // 1x1 class matrix.
            var bytes = File.ReadAllBytes(Path.Combine(FontFolder, "NotoSansMath-Regular.ttf"));
            int numGlyphs = new OpenTypeFont(bytes).MaxpTable.numGlyphs;
            var sequence = Enumerable.Range(1, numGlyphs - 1).Select(g => (ushort)g).ToArray();
            bytes = GsubTestFontBuilder.AppendMultipleSubst(bytes, 'a', sequence);
            var font = new OpenTypeFont(AppendClassKerningForEveryGlyph(bytes));

            var subset = font.CreateSubset("a".ToCharArray());

            Assert.AreEqual(numGlyphs, subset.SubsetGlyphMapping.Count);
            var table = subset.GposTable.LookupList.Lookups.SelectMany(l => l.SubTables).OfType<PairPosSubTableFormat2>().Single();
            Assert.AreEqual(1, table.Class1Count);
            Assert.AreEqual(1, table.Class2Count);
            Assert.AreEqual((-10, 0), Kerning(subset.GposTable, 1, 2));
        }
    }
}
