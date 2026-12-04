/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/04/2026         EPPlus Software AB           Tests for glyphs parsed on first access
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Glyph;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

namespace EPPlus.Fonts.OpenType.Tests.Tables
{
    /// <summary>
    /// Tests that the glyf table of a font read from data parses each glyph on first access,
    /// gives the same result as reading all glyphs, and is safe to read from several threads.
    /// </summary>
    [TestClass]
    public class LazyGlyfTableTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private static OpenTypeFont ReadFont(string fileName)
        {
            return new OpenTypeFont(File.ReadAllBytes(Path.Combine(FontFolder, fileName)));
        }

        private static byte[] GlyphBytes(Glyph glyph)
        {
            if (glyph == null)
                return null;

            using (var ms = new MemoryStream())
            using (var writer = new FontsBinaryWriter(ms))
            {
                glyph.Serialize(writer);
                writer.Flush();
                return ms.ToArray();
            }
        }

        [TestMethod]
        public void LoadFont_ParsesNoGlyphs()
        {
            var font = ReadFont("Roboto-Regular.ttf");

            Assert.IsNotNull(font.GlyfTable);
            Assert.AreEqual(0, font.GlyfTable.ParsedGlyphCount);
        }

        [DataTestMethod]
        [DataRow("Roboto-Regular.ttf")]
        [DataRow("EBGaramond-Regular.ttf")]
        [DataRow("BIZUDGothic-Regular.ttf")]
        public void GlyphCount_EqualsMaxpNumGlyphs(string fileName)
        {
            var font = ReadFont(fileName);

            Assert.AreEqual(font.MaxpTable.numGlyphs, font.GlyfTable.Glyphs.Count);
            Assert.AreEqual(0, font.GlyfTable.ParsedGlyphCount, "Count must not parse glyphs.");
        }

        [DataTestMethod]
        [DataRow("Roboto-Regular.ttf")]
        [DataRow("EBGaramond-Regular.ttf")]
        [DataRow("BIZUDGothic-Regular.ttf")]
        public void GetGlyph_GivesSameGlyphsAsEnumeration(string fileName)
        {
            // Enumeration parses in order with one shared reader; GetGlyph parses each glyph with its own reader.
            var enumerated = ReadFont(fileName).GlyfTable.Glyphs.Select(GlyphBytes).ToList();

            var glyf = ReadFont(fileName).GlyfTable;
            for (int id = enumerated.Count - 1; id >= 0; id--)
            {
                var single = GlyphBytes(glyf.GetGlyph((ushort)id));
                if (enumerated[id] == null)
                    Assert.IsNull(single, "Glyph " + id);
                else
                    CollectionAssert.AreEqual(enumerated[id], single, "Glyph " + id);
            }
        }

        [TestMethod]
        public void GetGlyph_ReturnsSameInstanceAsGlyphs()
        {
            var glyf = ReadFont("Roboto-Regular.ttf").GlyfTable;

            var a = glyf.GetGlyph(37); // 'A'
            Assert.IsNotNull(a);
            Assert.AreSame(a, glyf.Glyphs[37]);
            Assert.AreEqual(1, glyf.ParsedGlyphCount, "A glyph that is already parsed must not be parsed again.");

            // Enumeration parses the glyphs before it, but must reuse the one already parsed.
            Assert.AreSame(a, glyf.Glyphs.ElementAt(37));
        }

        [TestMethod]
        public void GetGlyph_OutOfRange_ReturnsNull()
        {
            var glyf = ReadFont("Roboto-Regular.ttf").GlyfTable;

            Assert.IsNull(glyf.GetGlyph(ushort.MaxValue));
            Assert.IsNull(glyf.GetGlyph((ushort)glyf.Glyphs.Count));
        }

        [TestMethod]
        public void SmallSubsetOfLargeFont_ParsesOnlyUsedGlyphs()
        {
            var font = ReadFont("BIZUDGothic-Regular.ttf");
            Assert.IsTrue(font.GlyfTable.Glyphs.Count > 10000, "Sanity check: the font must be large.");

            var subset = font.CreateSubset("Hej 日本語");

            Assert.IsNotNull(subset);
            Assert.IsTrue(font.GlyfTable.ParsedGlyphCount < 50,
                "Expected only the used glyphs and their components to be parsed, but " +
                font.GlyfTable.ParsedGlyphCount + " were parsed.");
        }

        [TestMethod]
        public void SubsetFromLazyFont_EqualsSubsetFromFullyParsedFont()
        {
            const string Text = "Hello Åäö, ﬁne 123";
            var lazy = ReadFont("Roboto-Regular.ttf");
            var full = ReadFont("Roboto-Regular.ttf");
            full.GlyfTable.Glyphs.ToList(); // Parse every glyph first.

            CollectionAssert.AreEqual(full.CreateSubset(Text).Serialize(), lazy.CreateSubset(Text).Serialize());
        }

        [TestMethod]
        public void GetGlyph_FromManyThreads_AllGetSameInstances()
        {
            var glyf = ReadFont("EBGaramond-Regular.ttf").GlyfTable;
            int count = glyf.Glyphs.Count;
            const int Threads = 8;

            var results = new Glyph[Threads][];
            Parallel.For(0, Threads, new ParallelOptions { MaxDegreeOfParallelism = Threads }, t =>
            {
                var glyphs = new Glyph[count];
                // Different start points and directions so threads race on the same glyphs.
                for (int n = 0; n < count; n++)
                {
                    int id = t % 2 == 0 ? (n + t * 97) % count : count - 1 - ((n + t * 97) % count);
                    glyphs[id] = glyf.GetGlyph((ushort)id);
                }
                results[t] = glyphs;
            });

            for (int id = 0; id < count; id++)
            {
                for (int t = 1; t < Threads; t++)
                    Assert.AreSame(results[0][id], results[t][id], "Glyph " + id + ", thread " + t);
                Assert.AreSame(results[0][id], glyf.Glyphs[id], "Glyph " + id);
            }
        }

        [TestMethod]
        public void Glyphs_IsReadOnly()
        {
            var glyf = ReadFont("Roboto-Regular.ttf").GlyfTable;

            Assert.IsNotInstanceOfType(glyf.Glyphs, typeof(ICollection<Glyph>));
        }
    }
}
