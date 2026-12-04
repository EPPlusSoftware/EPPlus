/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/03/2026         EPPlus Software AB           Subsets of hundreds to thousands of glyphs
 *************************************************************************************************/
using BenchmarkDotNet.Attributes;
using System;

namespace EPPlus.Fonts.OpenType.Benchmarks
{
    /// <summary>
    /// Subsets of realistic size, from a few hundred to a few thousand glyphs, and serializing
    /// them to the bytes that are embedded in a file. The existing SubsettingBenchmarks only
    /// cover short Latin strings.
    ///
    /// Fonts with CFF outlines (.otf) are not included: the library does not subset them. Web
    /// output references them by name and PDF output embeds the whole font.
    /// </summary>
    [MemoryDiagnoser]
    [SimpleJob(warmupCount: 2, iterationCount: 5)]
    public class LargeSubsetBenchmarks
    {
        public enum SubsetScenario
        {
            /// <summary>All kana and the first kanji of BIZ UDGothic, 500 characters.</summary>
            Japanese500,
            /// <summary>All kana and the first kanji of BIZ UDGothic, 2 500 characters.</summary>
            Japanese2500,
            /// <summary>Every BMP character in EB Garamond, with a large GSUB glyph closure.</summary>
            EBGaramondAll,
            /// <summary>Every BMP character in Noto Sans Arabic.</summary>
            ArabicAll,
        }

        [Params(SubsetScenario.Japanese500, SubsetScenario.Japanese2500,
                SubsetScenario.EBGaramondAll, SubsetScenario.ArabicAll)]
        public SubsetScenario Scenario { get; set; }

        private OpenTypeFontEngine _engine = null!;
        private OpenTypeFont _font = null!;
        private string _chars = string.Empty;
        private OpenTypeFont _subset = null!;

        [GlobalSetup]
        public void Setup()
        {
            _engine = BenchmarkFonts.CreateEngine();
            switch (Scenario)
            {
                case SubsetScenario.Japanese500:
                case SubsetScenario.Japanese2500:
                    _font = BenchmarkFonts.LoadFile(_engine, BenchmarkFonts.BizUdGothic);
                    _chars = BenchmarkFonts.GetMappedChars(_font,
                        Scenario == SubsetScenario.Japanese500 ? 500 : 2500,
                        (0x3040, 0x30FF), (0x4E00, 0x9FFF));
                    break;
                case SubsetScenario.EBGaramondAll:
                    _font = BenchmarkFonts.LoadFile(_engine, BenchmarkFonts.EBGaramond);
                    _chars = BenchmarkFonts.GetMappedChars(_font);
                    break;
                case SubsetScenario.ArabicAll:
                    _font = BenchmarkFonts.LoadFile(_engine, BenchmarkFonts.NotoSansArabic);
                    _chars = BenchmarkFonts.GetMappedChars(_font);
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(Scenario));
            }

            _subset = _font.CreateSubset(_chars);
            Console.WriteLine($"// {Scenario}: {_chars.Length} chars, {_font.GlyfTable?.Glyphs.Count ?? 0} glyphs in font, " +
                              $"{_subset.Serialize().Length / 1024} KB serialized subset");
        }

        [GlobalCleanup]
        public void Cleanup()
        {
            _engine.Dispose();
        }

        [Benchmark]
        public OpenTypeFont CreateSubset()
        {
            return _font.CreateSubset(_chars);
        }

        [Benchmark]
        public byte[] CreateSubset_AndSerialize()
        {
            return _font.CreateSubset(_chars).Serialize();
        }

        [Benchmark]
        public byte[] Serialize_PrebuiltSubset()
        {
            return _subset.Serialize();
        }
    }
}
