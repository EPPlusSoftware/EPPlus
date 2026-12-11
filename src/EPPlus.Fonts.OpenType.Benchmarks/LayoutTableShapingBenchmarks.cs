/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/03/2026         EPPlus Software AB           Shaping with fonts that have heavy layout tables
 *************************************************************************************************/
using BenchmarkDotNet.Attributes;
using EPPlus.Fonts.OpenType.TextShaping;
using OfficeOpenXml.Interfaces.Fonts;

namespace EPPlus.Fonts.OpenType.Benchmarks
{
    /// <summary>
    /// Shaping with fonts whose GSUB and GPOS tables are much larger than Roboto's: Oi (176 KB
    /// GPOS), Source Sans 3 (CFF outlines, 38 KB GSUB, 94 KB GPOS) and EB Garamond (82 KB GPOS).
    /// Roboto is included as the reference.
    /// </summary>
    [MemoryDiagnoser]
    [SimpleJob(warmupCount: 3, iterationCount: 5)]
    public class LayoutTableShapingBenchmarks
    {
        [Params(BenchmarkFonts.Roboto, BenchmarkFonts.Oi, BenchmarkFonts.SourceSans3, BenchmarkFonts.EBGaramond)]
        public string Font { get; set; } = BenchmarkFonts.Roboto;

        private OpenTypeFontEngine _engine = null!;
        private TextShaper _shaper = null!;
        private string _longLatin = string.Empty;

        [GlobalSetup]
        public void Setup()
        {
            _engine = BenchmarkFonts.CreateEngine();
            _shaper = new TextShaper(_engine, BenchmarkFonts.LoadFile(_engine, Font));

            _longLatin = BenchmarkFonts.Repeat(BenchmarkFonts.LatinSample, 11000);
        }

        [GlobalCleanup]
        public void Cleanup()
        {
            _engine.Dispose();
        }

        [Benchmark]
        public ShapedText Shape_Short()
        {
            return _shaper.Shape(BenchmarkFonts.LatinSample);
        }

        [Benchmark]
        public ShapedText Shape_Long()
        {
            return _shaper.Shape(_longLatin);
        }

        [Benchmark]
        public double[] ExtractCharWidths_Long()
        {
            return _shaper.ExtractCharWidths(_longLatin, 11f, ShapingOptions.Default);
        }
    }

    /// <summary>
    /// Shaping of complex scripts with fonts made for them: Arabic joining forms, ligatures and
    /// mark positioning, and Japanese text in a font with 12 638 glyphs.
    /// </summary>
    [MemoryDiagnoser]
    [SimpleJob(warmupCount: 3, iterationCount: 5)]
    public class ScriptShapingBenchmarks
    {
        private OpenTypeFontEngine _engine = null!;
        private TextShaper _arabicShaper = null!;
        private TextShaper _japaneseShaper = null!;
        private string _longArabic = string.Empty;
        private string _longJapanese = string.Empty;

        [GlobalSetup]
        public void Setup()
        {
            _engine = BenchmarkFonts.CreateEngine();
            _arabicShaper = new TextShaper(_engine, BenchmarkFonts.LoadFile(_engine, BenchmarkFonts.NotoSansArabic));
            _japaneseShaper = new TextShaper(_engine, BenchmarkFonts.LoadFile(_engine, BenchmarkFonts.BizUdGothic));
            _longArabic = BenchmarkFonts.Repeat(BenchmarkFonts.ArabicSample, 10000);
            _longJapanese = BenchmarkFonts.Repeat(BenchmarkFonts.JapaneseSample, 2000);
        }

        [GlobalCleanup]
        public void Cleanup()
        {
            _engine.Dispose();
        }

        [Benchmark]
        public ShapedText Shape_Arabic_Short()
        {
            return _arabicShaper.Shape(BenchmarkFonts.ArabicSample);
        }

        [Benchmark]
        public ShapedText Shape_Arabic_Long()
        {
            return _arabicShaper.Shape(_longArabic);
        }

        [Benchmark]
        public ShapedText Shape_Japanese_Long()
        {
            return _japaneseShaper.Shape(_longJapanese);
        }
    }
}
