/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/09/2026         EPPlus Software AB           CFF table: header, Top DICT and charset
 *************************************************************************************************/
using System;
using System.IO;
using static EPPlus.Fonts.OpenType.Tests.CffTestFontBuilder;

namespace EPPlus.Fonts.OpenType.Tests.Tables.Cff
{
    /// <summary>
    /// Loading the 'CFF ' table: the header, font name, Top DICT, glyph count and charset, and the
    /// GID to CID mapping of CID-keyed fonts. The CID-keyed fonts are Source Sans 3 with a crafted
    /// CFF table, see <see cref="CffTestFontBuilder"/>.
    /// </summary>
    [TestClass]
    public class CffTableTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        private static byte[] SourceSans3Bytes()
        {
            return File.ReadAllBytes(Path.Combine(FontFolder, "SourceSans3-Regular.otf"));
        }

        private static OpenTypeFont FontWithCff(byte[] cff)
        {
            return new OpenTypeFont(ReplaceCff(SourceSans3Bytes(), cff));
        }

        [TestMethod]
        public void SourceSans3_LoadsNameKeyedCffTable()
        {
            var font = new OpenTypeFont(SourceSans3Bytes());

            var cff = font.CffTable;

            Assert.IsNotNull(cff);
            Assert.AreEqual(1, cff.MajorVersion);
            Assert.AreEqual(1, cff.FontCount);
            Assert.AreEqual("SourceSans3-Regular", cff.FontName);
            Assert.IsFalse(cff.IsCidKeyed);
            Assert.AreEqual(2, cff.TopDict.CharstringType);
            Assert.IsTrue(cff.TopDict.CharStringsOffset > 0);
            Assert.IsTrue(cff.TopDict.PrivateDictOffset > 0);
            Assert.AreEqual(font.MaxpTable.numGlyphs, cff.GlyphCount);
            Assert.IsFalse(cff.Charset.IsPredefined);
            Assert.AreEqual(cff.GlyphCount, cff.Charset.Count);
        }

        [TestMethod]
        public void SourceSans3_GetCidReturnsGlyphId()
        {
            var cff = new OpenTypeFont(SourceSans3Bytes()).CffTable;

            Assert.AreEqual((ushort)0, cff.GetCid(0));
            Assert.AreEqual((ushort)42, cff.GetCid(42));
        }

        [TestMethod]
        public void TrueTypeFont_HasNoCffTable()
        {
            var font = new OpenTypeFont(File.ReadAllBytes(Path.Combine(FontFolder, "Roboto-Regular.ttf")));

            Assert.IsFalse(font.HasCffOutlines);
            Assert.IsNull(font.CffTable);
        }

        [TestMethod]
        public void CidKeyed_CharsetFormat0_ReturnsCidPerGlyph()
        {
            // GIDs 1..4 -> CIDs 10, 20, 21, 5
            var cff = FontWithCff(BuildCff(true, CharsetFormat0(10, 20, 21, 5), 5)).CffTable;

            Assert.IsTrue(cff.IsCidKeyed);
            Assert.AreEqual(0, cff.Charset.Format);
            Assert.AreEqual(5, cff.GlyphCount);
            CollectionAssert.AreEqual(new ushort[] { 0, 10, 20, 21, 5 }, Cids(cff, 5));
        }

        [TestMethod]
        public void CidKeyed_CharsetFormat1_ReturnsCidsOfRanges()
        {
            // 3 glyphs from CID 100, then 2 from CID 7
            var cff = FontWithCff(BuildCff(true, CharsetFormat1(new[] { 100, 2 }, new[] { 7, 1 }), 6)).CffTable;

            Assert.AreEqual(1, cff.Charset.Format);
            CollectionAssert.AreEqual(new ushort[] { 0, 100, 101, 102, 7, 8 }, Cids(cff, 6));
        }

        [TestMethod]
        public void CidKeyed_CharsetFormat2_ReturnsCidsOfRanges()
        {
            // 300 glyphs from CID 1000 need a Card16 count.
            var cff = FontWithCff(BuildCff(true, CharsetFormat2(new[] { 1000, 299 }), 301)).CffTable;

            Assert.AreEqual(2, cff.Charset.Format);
            Assert.AreEqual((ushort)0, cff.GetCid(0));
            Assert.AreEqual((ushort)1000, cff.GetCid(1));
            Assert.AreEqual((ushort)1299, cff.GetCid(300));
        }

        [TestMethod]
        public void CidKeyed_GlyphIdOutsideCharset_ReturnsGlyphId()
        {
            var cff = FontWithCff(BuildCff(true, CharsetFormat0(10, 20, 21, 5), 5)).CffTable;

            Assert.AreEqual((ushort)7, cff.GetCid(7));
        }

        [TestMethod]
        public void NameKeyed_CharsetHoldsStringIds_GetCidReturnsGlyphId()
        {
            // Without ROS the charset holds string IDs of glyph names, not CIDs.
            var cff = FontWithCff(BuildCff(false, CharsetFormat0(10, 20, 21, 5), 5)).CffTable;

            Assert.IsFalse(cff.IsCidKeyed);
            Assert.AreEqual((ushort)20, cff.Charset.GetValue(2));
            Assert.AreEqual((ushort)2, cff.GetCid(2));
        }

        [TestMethod]
        public void MalformedCffTable_IsIgnoredWithLoadWarning()
        {
            // Charset format 3 does not exist.
            var font = FontWithCff(BuildCff(true, new byte[] { 3, 0, 0 }, 2));

            Assert.IsTrue(font.HasCffOutlines);
            Assert.IsNull(font.CffTable);
            var warnings = font._tblSettings.GetLoadWarnings();
            Assert.AreEqual(1, warnings.Length);
            StringAssert.Contains(warnings[0], "CFF");
        }

        [TestMethod]
        public void TruncatedCffTable_IsIgnoredWithLoadWarning()
        {
            var cff = BuildCff(true, CharsetFormat0(10, 20, 21, 5), 5);
            var truncated = new byte[12];
            Array.Copy(cff, truncated, truncated.Length);

            var font = FontWithCff(truncated);

            Assert.IsNull(font.CffTable);
            Assert.AreEqual(1, font._tblSettings.GetLoadWarnings().Length);
        }

        private static ushort[] Cids(Fonts.OpenType.Tables.Cff.CffTable cff, int glyphCount)
        {
            var cids = new ushort[glyphCount];
            for (int gid = 0; gid < glyphCount; gid++)
                cids[gid] = cff.GetCid((ushort)gid);
            return cids;
        }
    }
}
