/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/03/2026         EPPlus Software AB           Shaping mixed scripts through fallback fonts
 *************************************************************************************************/
using BenchmarkDotNet.Attributes;
using EPPlus.Fonts.OpenType.TextShaping;
using OfficeOpenXml.Interfaces.Fonts;
using System;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Benchmarks
{
    /// <summary>
    /// Shaping text that mixes Latin, Japanese, Arabic and emoji with Roboto as the primary
    /// font. Characters Roboto lacks go through the script fallbacks, which point at fonts in
    /// the benchmark's Fonts folder, and the built-in emoji font.
    /// </summary>
    [MemoryDiagnoser]
    [SimpleJob(warmupCount: 3, iterationCount: 5)]
    public class FallbackShapingBenchmarks
    {
        private OpenTypeFontEngine _warmEngine = null!;
        private TextShaper _warmShaper = null!;
        private OpenTypeFontEngine? _coldEngine;
        private string _longMixed = string.Empty;
        private string _longLatin = string.Empty;

        [GlobalSetup]
        public void Setup()
        {
            _longMixed = BenchmarkFonts.Repeat(BenchmarkFonts.MixedSample, 10000);
            _longLatin = BenchmarkFonts.Repeat(BenchmarkFonts.LatinSample, 10000);

            _warmEngine = CreateEngine();
            _warmShaper = CreateShaper(_warmEngine);
            _warmShaper.Shape(BenchmarkFonts.MixedSample);

            // Make sure the benchmark measures what it claims: the mixed text must reach the
            // Japanese, Arabic and emoji fallbacks, not fall back to .notdef.
            var used = _warmShaper.GetUsedFonts().Select(f => f.FullName).ToList();
            Console.WriteLine("// Fonts used for the mixed text: " + string.Join(", ", used));
            if (used.Count < 4)
                throw new InvalidOperationException("Expected the mixed text to use four fonts, got: " + string.Join(", ", used));
        }

        [GlobalCleanup]
        public void Cleanup()
        {
            _warmEngine.Dispose();
            _coldEngine?.Dispose();
        }

        private static OpenTypeFontEngine CreateEngine()
        {
            return BenchmarkFonts.CreateEngine(configure: cfg =>
            {
                cfg.SetScriptFallback(UnicodeScript.Han, "BIZ UDGothic");
                cfg.SetScriptFallback(UnicodeScript.Hiragana, "BIZ UDGothic");
                cfg.SetScriptFallback(UnicodeScript.Katakana, "BIZ UDGothic");
                cfg.SetScriptFallback(UnicodeScript.Arabic, "Noto Sans Arabic");
            });
        }

        private static TextShaper CreateShaper(OpenTypeFontEngine engine)
        {
            return new TextShaper(engine, engine.LoadFont("Roboto", FontSubFamily.Regular));
        }

        [IterationSetup(Target = nameof(Shape_Mixed_ColdEngine))]
        public void ColdSetup()
        {
            _coldEngine?.Dispose();
            _coldEngine = CreateEngine();
        }

        /// <summary>
        /// Latin-only text through the same shaper, as the reference.
        /// </summary>
        [Benchmark(Baseline = true)]
        public ShapedText Shape_LatinOnly_Long()
        {
            return _warmShaper.Shape(_longLatin);
        }

        [Benchmark]
        public ShapedText Shape_Mixed_Short()
        {
            return _warmShaper.Shape(BenchmarkFonts.MixedSample);
        }

        [Benchmark]
        public ShapedText Shape_Mixed_Long()
        {
            return _warmShaper.Shape(_longMixed);
        }

        /// <summary>
        /// A new engine shapes the mixed cell text, so the primary font and every fallback font
        /// is resolved and parsed again. The process-wide scanner caches are warm after the
        /// first iteration; FontDirectoryScanBenchmarks measures those cold.
        /// </summary>
        [Benchmark]
        public ShapedText Shape_Mixed_ColdEngine()
        {
            return CreateShaper(_coldEngine!).Shape(BenchmarkFonts.MixedSample);
        }
    }
}
