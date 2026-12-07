/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/04/2026         EPPlus Software AB           Small subsets of newly loaded fonts
 *************************************************************************************************/
using BenchmarkDotNet.Attributes;
using System;
using System.IO;

namespace EPPlus.Fonts.OpenType.Benchmarks
{
    /// <summary>
    /// What an export does for each embedded font: load the font and make a small subset of the
    /// characters a workbook uses. LargeSubsetBenchmarks reuse a loaded font, so the cost of
    /// reading glyphs the first time is not part of them. GetFromBytes does not cache, so every
    /// invocation reads the font from its bytes.
    /// </summary>
    [MemoryDiagnoser]
    [SimpleJob(warmupCount: 2, iterationCount: 5)]
    public class ColdSubsetBenchmarks
    {
        public enum ColdScenario
        {
            /// <summary>Roboto, 1 294 glyphs, short Latin text.</summary>
            RobotoShortText,
            /// <summary>EB Garamond, large GSUB, short Latin text.</summary>
            EBGaramondShortText,
            /// <summary>BIZ UDGothic, 12 638 glyphs, a few Latin and Japanese characters.</summary>
            BizUdGothicShortText,
        }

        [Params(ColdScenario.RobotoShortText, ColdScenario.EBGaramondShortText, ColdScenario.BizUdGothicShortText)]
        public ColdScenario Scenario { get; set; }

        private OpenTypeFontEngine _engine = null!;
        private byte[] _bytes = null!;
        private string _text = string.Empty;

        [GlobalSetup]
        public void Setup()
        {
            _engine = BenchmarkFonts.CreateEngine();
            string file;
            switch (Scenario)
            {
                case ColdScenario.RobotoShortText:
                    file = BenchmarkFonts.Roboto;
                    _text = "Sales 2026, Q1–Q4: 12 345,67 kr";
                    break;
                case ColdScenario.EBGaramondShortText:
                    file = BenchmarkFonts.EBGaramond;
                    _text = "Sales 2026, Q1–Q4: 12 345,67 kr";
                    break;
                case ColdScenario.BizUdGothicShortText:
                    file = BenchmarkFonts.BizUdGothic;
                    _text = "売上 2026 第1四半期 合計";
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(Scenario));
            }
            _bytes = File.ReadAllBytes(Path.Combine(BenchmarkFonts.FontsPath, file));
        }

        [GlobalCleanup]
        public void Cleanup()
        {
            _engine.Dispose();
        }

        /// <summary>Loading alone, for reference.</summary>
        [Benchmark(Baseline = true)]
        public OpenTypeFont Load()
        {
            return _engine.GetFromBytes(_bytes);
        }

        [Benchmark]
        public byte[] Load_Subset_Serialize()
        {
            return _engine.GetFromBytes(_bytes).CreateSubset(_text).Serialize();
        }
    }
}
