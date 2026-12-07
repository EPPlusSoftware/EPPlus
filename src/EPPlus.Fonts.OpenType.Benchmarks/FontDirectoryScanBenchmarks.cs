/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/03/2026         EPPlus Software AB           First lookup in a folder with many fonts
 *************************************************************************************************/
using BenchmarkDotNet.Attributes;
using OfficeOpenXml.Interfaces.Fonts;
using System;
using System.IO;
using System.Linq;

namespace EPPlus.Fonts.OpenType.Benchmarks
{
    /// <summary>
    /// The first font lookup of a new engine whose font folder holds many files, as a system
    /// font folder does. The folder is filled with renamed copies of the benchmark's fonts.
    ///
    /// The directory listing and the scanned face info are cached per process, keyed by path.
    /// The "FirstInProcess" benchmarks therefore get a folder at a new path every iteration, which
    /// is what a process sees the first time it looks for a font. The "NewEngine" benchmarks
    /// reuse one folder, so only the engine's own caches are cold.
    /// </summary>
    [MemoryDiagnoser]
    [SimpleJob(warmupCount: 2, iterationCount: 5)]
    public class FontDirectoryScanBenchmarks
    {
        [Params(50, 500)]
        public int FileCount { get; set; }

        private string _root = string.Empty;
        private string _sharedFolder = string.Empty;
        private string _iterationFolder = string.Empty;
        private int _iteration;
        private OpenTypeFontEngine? _coldEngine;
        private OpenTypeFontEngine _warmEngine = null!;

        [GlobalSetup]
        public void Setup()
        {
            _root = Path.Combine(Path.GetTempPath(), "EPPlusFontScanBenchmark_" + Guid.NewGuid().ToString("N"));
            _sharedFolder = Path.Combine(_root, "shared");
            FillFolder(_sharedFolder);

            _warmEngine = BenchmarkFonts.CreateEngine(_sharedFolder);
            _warmEngine.LoadFont("Roboto", FontSubFamily.Regular);
        }

        [GlobalCleanup]
        public void Cleanup()
        {
            _warmEngine.Dispose();
            _coldEngine?.Dispose();
            TryDelete(_root);
        }

        private void FillFolder(string folder)
        {
            Directory.CreateDirectory(folder);

            // Fonts other than Roboto, so a lookup of Roboto has to look through the copies.
            var sources = Directory.GetFiles(BenchmarkFonts.FontsPath)
                .Where(f => (f.EndsWith(".ttf", StringComparison.OrdinalIgnoreCase) || f.EndsWith(".otf", StringComparison.OrdinalIgnoreCase))
                            && !Path.GetFileName(f).StartsWith("Roboto", StringComparison.OrdinalIgnoreCase))
                .OrderBy(f => f, StringComparer.Ordinal)
                .ToArray();

            for (int i = 0; i < FileCount - 1; i++)
            {
                var source = sources[i % sources.Length];
                File.Copy(source, Path.Combine(folder, $"font{i:D4}{Path.GetExtension(source)}"));
            }
            File.Copy(Path.Combine(BenchmarkFonts.FontsPath, BenchmarkFonts.Roboto), Path.Combine(folder, "zz-Roboto-Regular.ttf"));
        }

        private static void TryDelete(string folder)
        {
            try
            {
                if (Directory.Exists(folder))
                    Directory.Delete(folder, true);
            }
            catch (IOException)
            {
                // A file still held open must not fail the run; the temp folder is cleaned later.
            }
            catch (UnauthorizedAccessException)
            {
            }
        }

        [IterationSetup(Targets = new[] { nameof(FirstInProcess_ExistingFont), nameof(FirstInProcess_MissingFont) })]
        public void FirstInProcessSetup()
        {
            _coldEngine?.Dispose();
            TryDelete(_iterationFolder);
            _iterationFolder = Path.Combine(_root, "iteration" + _iteration++);
            FillFolder(_iterationFolder);
            _coldEngine = BenchmarkFonts.CreateEngine(_iterationFolder);
        }

        [IterationSetup(Targets = new[] { nameof(NewEngine_ExistingFont), nameof(NewEngine_MissingFont) })]
        public void NewEngineSetup()
        {
            _coldEngine?.Dispose();
            _coldEngine = BenchmarkFonts.CreateEngine(_sharedFolder);
        }

        /// <summary>
        /// The first lookup in a folder the process has never seen: listing and scanning every file.
        /// </summary>
        [Benchmark]
        public OpenTypeFont FirstInProcess_ExistingFont()
        {
            return _coldEngine!.LoadFont("Roboto", FontSubFamily.Regular);
        }

        /// <summary>
        /// As above, for a name no file has, which then falls back to the built-in font.
        /// </summary>
        [Benchmark]
        public OpenTypeFont FirstInProcess_MissingFont()
        {
            return _coldEngine!.LoadFont("No Such Font", FontSubFamily.Regular);
        }

        [Benchmark]
        public OpenTypeFont NewEngine_ExistingFont()
        {
            return _coldEngine!.LoadFont("Roboto", FontSubFamily.Regular);
        }

        [Benchmark]
        public OpenTypeFont NewEngine_MissingFont()
        {
            return _coldEngine!.LoadFont("No Such Font", FontSubFamily.Regular);
        }

        [Benchmark(Baseline = true)]
        public OpenTypeFont WarmLookup()
        {
            return _warmEngine.LoadFont("Roboto", FontSubFamily.Regular);
        }
    }
}
