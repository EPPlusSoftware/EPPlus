/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/03/2026         EPPlus Software AB           Benchmarks for the font and kerning caches
 *************************************************************************************************/
using BenchmarkDotNet.Attributes;
using EPPlus.Fonts.OpenType.TextShaping;
using OfficeOpenXml.Interfaces.Fonts;
using System;
using System.IO;
using System.Text;

namespace EPPlus.Fonts.OpenType.Benchmarks
{
    /// <summary>
    /// Benchmarks for the caches that keep memory use bounded: parsed fonts shared between font
    /// names that resolve to the same file, and the kerning cache of a shaper.
    /// </summary>
    [MemoryDiagnoser]
    [SimpleJob(warmupCount: 3, iterationCount: 5)]
    public class FontCacheBenchmarks
    {
        private const int UnknownNameCount = 200;
        private const string SampleText = "The quick brown fox jumps over the lazy dog. AVAWAY Tolerance.";

        private string _fontsPath = string.Empty;
        private string _longVariedText = string.Empty;
        private OpenTypeFontEngine _engine = null!;
        private OpenTypeFont _roboto = null!;
        private TextShaper _warmShaper = null!;

        [GlobalSetup]
        public void Setup()
        {
            _fontsPath = Path.Combine(AppContext.BaseDirectory, "Fonts");
            if (!Directory.Exists(_fontsPath))
                throw new DirectoryNotFoundException($"Fonts directory not found: {_fontsPath}");

            _engine = CreateEngine();
            _roboto = _engine.LoadFont("Roboto", FontSubFamily.Regular);
            _warmShaper = new TextShaper(_engine, _roboto);
            _warmShaper.Shape(SampleText);

            // Latin text with many distinct glyph pairs, more than the kerning cache holds.
            var random = new Random(1);
            var text = new StringBuilder();
            for (int i = 0; i < 200000; i++)
                text.Append((char)random.Next(0x21, 0x17F));
            _longVariedText = text.ToString();
        }

        [GlobalCleanup]
        public void Cleanup()
        {
            _engine.Dispose();
        }

        private OpenTypeFontEngine CreateEngine()
        {
            return new OpenTypeFontEngine(cfg =>
            {
                cfg.FontDirectories.Add(_fontsPath);
                cfg.SearchSystemDirectories = false;
            });
        }

        /// <summary>
        /// A new engine loads 200 font names it cannot find. Every name falls back to the same
        /// built-in font, which is parsed once and shared.
        /// </summary>
        [Benchmark]
        public int LoadFont_ManyUnknownNames()
        {
            using (var engine = CreateEngine())
            {
                int loaded = 0;
                for (int i = 0; i < UnknownNameCount; i++)
                {
                    if (engine.LoadFont("NoSuchFont" + i, FontSubFamily.Regular) != null)
                        loaded++;
                }
                return loaded;
            }
        }

        /// <summary>
        /// A new shaper shapes 200 000 characters of varied Latin text. The kerning cache fills up
        /// and starts over.
        /// </summary>
        [Benchmark]
        public ShapedText Shape_LongVariedText()
        {
            return new TextShaper(_engine, _roboto).Shape(_longVariedText);
        }

        /// <summary>
        /// A shaper whose kerning cache already holds every pair of the text shapes it again,
        /// the common case.
        /// </summary>
        [Benchmark]
        public ShapedText Shape_WarmKerningCache()
        {
            return _warmShaper.Shape(SampleText);
        }
    }
}
