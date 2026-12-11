/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/03/2026         EPPlus Software AB           Shared font setup for the benchmarks
 *************************************************************************************************/
using OfficeOpenXml.Interfaces.Fonts;
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace EPPlus.Fonts.OpenType.Benchmarks
{
    /// <summary>
    /// Font files and sample texts shared by the benchmarks. Every font is read from the
    /// benchmark's own Fonts folder, so the results do not depend on what is installed on the
    /// machine running them.
    /// </summary>
    internal static class BenchmarkFonts
    {
        public const string Roboto = "Roboto-Regular.ttf";
        public const string BizUdGothic = "BIZUDGothic-Regular.ttf";
        public const string NotoSansArabic = "NotoSansArabic-Regular.ttf";
        public const string Oi = "Oi-Regular.ttf";
        public const string SourceSans3 = "SourceSans3-Regular.otf";
        public const string EBGaramond = "EBGaramond-Regular.ttf";

        public static string FontsPath
        {
            get
            {
                var path = Path.Combine(AppContext.BaseDirectory, "Fonts");
                if (!Directory.Exists(path))
                    throw new DirectoryNotFoundException($"Fonts directory not found: {path}");
                return path;
            }
        }

        /// <summary>
        /// An engine that only searches the given folder, or the benchmark's Fonts folder.
        /// </summary>
        public static OpenTypeFontEngine CreateEngine(string? folder = null, Action<IEpplusFontConfiguration>? configure = null)
        {
            var path = folder ?? FontsPath;
            return new OpenTypeFontEngine(cfg =>
            {
                cfg.FontDirectories.Add(path);
                cfg.SearchSystemDirectories = false;
                configure?.Invoke(cfg);
            });
        }

        /// <summary>
        /// Loads a font file directly, bypassing name resolution.
        /// </summary>
        public static OpenTypeFont LoadFile(OpenTypeFontEngine engine, string fileName)
        {
            return engine.GetFromBytes(File.ReadAllBytes(Path.Combine(FontsPath, fileName)));
        }

        /// <summary>
        /// The characters of the Basic Multilingual Plane that the font maps, in code point
        /// order, optionally limited to the given ranges and count.
        /// </summary>
        public static string GetMappedChars(OpenTypeFont font, int maxCount = int.MaxValue, params (int First, int Last)[] ranges)
        {
            if (ranges.Length == 0)
                ranges = new[] { (0x20, 0xFFFF) };

            var sb = new StringBuilder();
            foreach (var (first, last) in ranges)
            {
                for (int cp = first; cp <= last && sb.Length < maxCount; cp++)
                {
                    if (cp >= 0xD800 && cp <= 0xDFFF)
                        continue;
                    if (font.CmapTable.TryGetGlyphId((uint)cp, out var glyphId) && glyphId != 0)
                        sb.Append((char)cp);
                }
            }
            return sb.ToString();
        }

        public static string Repeat(string text, int minLength)
        {
            var sb = new StringBuilder(minLength + text.Length);
            while (sb.Length < minLength)
                sb.Append(text).Append(' ');
            return sb.ToString();
        }

        public const string LatinSample =
            "The quick brown fox jumps over the lazy dog. Office efficiency, AVAWAY Tolerance 2026.";

        // Arabic with joining forms, lam-alef ligatures and vowel marks.
        public const string ArabicSample =
            "مرحبا بالعالم، هذا نص تجريبي لقياس أداء تشكيل النص العربي. " +
            "اَلْكِتَابُ مُفِيدٌ جِدًّا وَالْمَكْتَبَةُ لَا تُغْلَقُ أَبَدًا.";

        // Japanese with kanji, hiragana, katakana and full-width punctuation.
        public const string JapaneseSample =
            "東京都の天気は晴れです。今日は午後三時から会議があります。" +
            "データベースのテキストをコンピューターで計測します。";

        // One spreadsheet cell's worth of mixed scripts: Latin, Japanese, Arabic and emoji.
        public const string MixedSample =
            "Total 東京支店 1 234,50 € — الإجمالي ٣٤٥ ✅ 🚀 Q3 売上高 مبيعات 👍🏽";
    }
}
