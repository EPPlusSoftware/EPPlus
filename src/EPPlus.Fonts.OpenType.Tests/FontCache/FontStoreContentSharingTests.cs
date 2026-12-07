/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/02/2026         EPPlus Software AB           Tests for sharing parsed fonts between names
 *************************************************************************************************/
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml.Interfaces.Fonts;
using System;
using System.Collections.Generic;
using System.IO;

namespace EPPlus.Fonts.OpenType.Tests.FontCache
{
    /// <summary>
    /// Tests that the font store parses a font file once, even when it is requested under many
    /// names. Every name the resolver cannot find falls back to the same font, and a spreadsheet
    /// can use any number of distinct font names, so without sharing each name would keep its own
    /// parsed copy of the same font.
    /// </summary>
    [TestClass]
    public class FontStoreContentSharingTests : FontTestBase
    {
        public override TestContext? TestContext { get; set; }

        /// <summary>
        /// Returns a new copy of the bytes registered for a name on every call, like a resolver
        /// that reads the font file from disk.
        /// </summary>
        private class CopyingResolver : IFontResolver
        {
            private readonly Dictionary<string, byte[]> _fonts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);

            internal void Add(string fontName, byte[] bytes)
            {
                _fonts[fontName] = bytes;
            }

            public byte[] ResolveFont(string fontName, FontSubFamily subFamily)
            {
                byte[] bytes;
                return _fonts.TryGetValue(fontName, out bytes) ? (byte[])bytes.Clone() : null;
            }
        }

        private static byte[] ReadTestFont(string fileName)
        {
            return File.ReadAllBytes(Path.Combine(FontFolder, fileName));
        }

        private static OpenTypeFontEngine CreateEngine(IFontResolver resolver)
        {
            return new OpenTypeFontEngine(cfg => cfg.FontResolver = resolver);
        }

        private static OpenTypeFontEngine CreateTestFolderEngine()
        {
            return new OpenTypeFontEngine(cfg =>
            {
                foreach (var folder in FontFolders)
                    cfg.FontDirectories.Add(folder);
                cfg.SearchSystemDirectories = false;
            });
        }

        [TestMethod]
        public void LoadFont_UnknownNamesFallingBackToSameFont_ShareParsedFont()
        {
            using (var engine = CreateTestFolderEngine())
            {
                var font1 = engine.LoadFont("NoSuchFont1");
                var font2 = engine.LoadFont("NoSuchFont2");

                Assert.IsNotNull(font1);
                Assert.AreEqual("Archivo Narrow", font1.GetEnglishFontFamilyName());
                Assert.AreSame(font1, font2);
            }
        }

        [TestMethod]
        public void LoadFont_ResolverReturningFreshCopies_SharesParsedFont()
        {
            var roboto = ReadTestFont("Roboto-Regular.ttf");
            var resolver = new CopyingResolver();
            resolver.Add("Name1", roboto);
            resolver.Add("Name2", roboto);

            using (var engine = CreateEngine(resolver))
            {
                var font1 = engine.LoadFont("Name1");
                var font2 = engine.LoadFont("Name2");

                Assert.IsNotNull(font1);
                Assert.AreSame(font1, font2);
                // A repeated name is still answered from the cache by name.
                Assert.AreSame(font1, engine.LoadFont("Name1"));
            }
        }

        [TestMethod]
        public void LoadFont_SameLengthDifferentContent_DoesNotShare()
        {
            var roboto = ReadTestFont("Roboto-Regular.ttf");
            // Change the checksum of the first table record. The font still parses, and the two
            // files have the same length but different content.
            var changed = (byte[])roboto.Clone();
            changed[12 + 4] ^= 0xFF;
            var resolver = new CopyingResolver();
            resolver.Add("Original", roboto);
            resolver.Add("Changed", changed);

            using (var engine = CreateEngine(resolver))
            {
                var original = engine.LoadFont("Original");
                var other = engine.LoadFont("Changed");

                Assert.IsNotNull(original);
                Assert.IsNotNull(other);
                Assert.AreNotSame(original, other);
            }
        }

        [TestMethod]
        public void LoadFont_DifferentFonts_DoNotShare()
        {
            using (var engine = CreateTestFolderEngine())
            {
                var roboto = engine.LoadFont("Roboto");
                var openSans = engine.LoadFont("Open Sans");

                Assert.AreEqual("Roboto", roboto.GetEnglishFontFamilyName());
                Assert.AreEqual("Open Sans", openSans.GetEnglishFontFamilyName());
                Assert.AreNotSame(roboto, openSans);
            }
        }

        [TestMethod]
        public void ClearFontCache_ThenLoad_ParsesAgain()
        {
            using (var engine = CreateTestFolderEngine())
            {
                var before = engine.LoadFont("NoSuchFont1");
                engine.ClearFontCache();
                var after = engine.LoadFont("NoSuchFont2");

                Assert.IsNotNull(after);
                Assert.AreNotSame(before, after);
            }
        }
    }
}
