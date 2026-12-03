/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/03/2026         EPPlus Software AB           Tests for the kerning cache
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.TextShaping;
using EPPlus.Fonts.OpenType.TextShaping.Kerning;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml.Interfaces.Fonts;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Tests.TextShaping
{
    /// <summary>
    /// Tests that the kerning cache keeps values apart per glyph pair, script and language, holds
    /// at most KerningCache.MaxEntries pairs, and that starting over never changes kerning.
    /// </summary>
    [TestClass]
    public class KerningCacheTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private const string SampleText = "AVAWAY To Ta Ty Yo We Wa LT P. F, V. \"Tolerance\"";

        [TestMethod]
        public void TryGet_ReturnsStoredValue()
        {
            var cache = new KerningCache();
            cache.Set(10, 20, "latn", null, -42);

            Assert.IsTrue(cache.TryGet(10, 20, "latn", null, out short value));
            Assert.AreEqual((short)-42, value);
        }

        [TestMethod]
        public void TryGet_MissingPair_ReturnsFalse()
        {
            var cache = new KerningCache();
            cache.Set(10, 20, "latn", null, -42);

            Assert.IsFalse(cache.TryGet(10, 21, "latn", null, out _));
            Assert.IsFalse(cache.TryGet(10, 20, "grek", null, out _));
        }

        [TestMethod]
        public void Values_AreKeptPerScriptAndLanguage()
        {
            var cache = new KerningCache();
            cache.Set(1, 2, "latn", null, 1);
            cache.Set(1, 2, "cyrl", null, 2);
            cache.Set(1, 2, "latn", "TRK", 3);
            cache.Set(1, 2, null, null, 4);

            Assert.IsTrue(cache.TryGet(1, 2, "latn", null, out short latin));
            Assert.IsTrue(cache.TryGet(1, 2, "cyrl", null, out short cyrillic));
            Assert.IsTrue(cache.TryGet(1, 2, "latn", "TRK", out short turkish));
            Assert.IsTrue(cache.TryGet(1, 2, null, null, out short noScript));
            Assert.AreEqual((short)1, latin);
            Assert.AreEqual((short)2, cyrillic);
            Assert.AreEqual((short)3, turkish);
            Assert.AreEqual((short)4, noScript);
            Assert.AreEqual(4, cache.Count);
        }

        [TestMethod]
        public void Values_DistinguishGlyphOrder()
        {
            var cache = new KerningCache();
            cache.Set(1, 2, "latn", null, -10);
            cache.Set(2, 1, "latn", null, -20);

            Assert.IsTrue(cache.TryGet(1, 2, "latn", null, out short forward));
            Assert.IsTrue(cache.TryGet(2, 1, "latn", null, out short backward));
            Assert.AreEqual((short)-10, forward);
            Assert.AreEqual((short)-20, backward);
        }

        [TestMethod]
        public void Set_BeyondMaxEntries_StaysWithinLimit()
        {
            var cache = new KerningCache();
            int pairs = KerningCache.MaxEntries + 1;
            for (int i = 0; i < pairs; i++)
                cache.Set((ushort)(i >> 8), (ushort)(i & 0xFF), "latn", null, (short)(i & 0x7FFF));

            Assert.IsTrue(cache.Count <= KerningCache.MaxEntries, "Count " + cache.Count + " exceeds MaxEntries.");
            int last = pairs - 1;
            Assert.IsTrue(cache.TryGet((ushort)(last >> 8), (ushort)(last & 0xFF), "latn", null, out short value));
            Assert.AreEqual((short)(last & 0x7FFF), value);
        }

        [TestMethod]
        public void GetKerning_AfterCacheHasStartedOver_GivesSameValues()
        {
            var font = TestFolderEngine.LoadFont("Roboto", FontSubFamily.Regular);
            var glyphs = new TextShaper(TestFolderEngine, font).Shape(SampleText).Glyphs.Select(g => g.GlyphId).ToArray();

            var reference = new KerningProvider(font);
            var used = new KerningProvider(font);
            // More distinct pairs than the cache holds, so it starts over at least once.
            for (int left = 0; left < 300; left++)
                for (int right = 0; right < 300; right++)
                    used.GetKerning((ushort)left, (ushort)right, "latn", null);

            int kerned = 0;
            for (int i = 0; i + 1 < glyphs.Length; i++)
            {
                short expected = reference.GetKerning(glyphs[i], glyphs[i + 1], "latn", null);
                Assert.AreEqual(expected, used.GetKerning(glyphs[i], glyphs[i + 1], "latn", null));
                if (expected != 0)
                    kerned++;
            }
            Assert.IsTrue(kerned > 0, "The sample text should contain kerned pairs.");
        }
    }
}
