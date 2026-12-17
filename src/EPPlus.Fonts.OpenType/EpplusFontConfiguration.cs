/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  02/27/2026         EPPlus Software AB           Replaces FontResolutionConfig
  05/06/2026         EPPlus Software AB           Property-based transactional configuration
  05/20/2026         EPPlus Software AB           Added per-script glyph fallback configuration
  10/08/2026         EPPlus Software AB           Added Logger for font and glyph selection diagnostics
  12/09/2026         EPPlus Software AB           Added default Symbol chain
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Logging;
using OfficeOpenXml.Interfaces.Fonts;
using System;
using System.Collections.Generic;

namespace EPPlus.Fonts.OpenType.FontResolver
{
    /// <summary>
    /// Concrete implementation of <see cref="IEpplusFontConfiguration"/>.
    /// Created by <see cref="OpenTypeFontEngine"/> — not instantiated by user code.
    /// Mutations are intended to happen inside the configuration callback passed to the engine
    /// constructor, or to <c>ExcelWorkbook.ConfigureFonts</c>, which forwards to it.
    ///
    /// The engine keeps a reference to this instance rather than copying it, and reads different
    /// properties at different times: <see cref="FontDirectories"/> and
    /// <see cref="SearchSystemDirectories"/> are read once while the resolver is built, so
    /// changing them after the callback returns has no effect, whereas
    /// <see cref="FontFallbacks"/>, the per-script chains,
    /// <see cref="MetricsFallback"/> and <see cref="Logger"/> are read on each font resolution
    /// and so do take effect.
    /// Callers should not rely on either behaviour; treat the configuration as fixed once the
    /// callback returns and create a new engine to change it.
    /// </summary>
    internal class EpplusFontConfiguration : IEpplusFontConfiguration
    {
        private readonly List<string> _fontDirectories = new List<string>();
        private readonly Dictionary<string, string[]> _fontFallbacks =
            new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<UnicodeScript, string[]> _scriptFallbacks =
            new Dictionary<UnicodeScript, string[]>();

        private Func<FontEmbeddingInfo, FontEmbeddingDecision> _onFontEmbedding;


        public EpplusFontConfiguration()
        {
            SearchSystemDirectories = true;
            MetricsFallback = MetricsFallbackMode.WhenFontMissing;
            ApplyDefaultScriptFallbacks();
            ApplyDefaultWebFontSubstitutions();
        }

        /// <inheritdoc/>
        public IList<string> FontDirectories
        {
            get { return _fontDirectories; }
        }

        /// <inheritdoc/>
        public bool SearchSystemDirectories { get; set; }

        /// <inheritdoc/>
        public IFontResolver FontResolver { get; set; }

        /// <inheritdoc/>
        public IFontLogger Logger { get; set; }

        /// <summary>
        /// The configured logger, or a logger that is never enabled when none is configured.
        /// Never null, so callers can use it without a null check.
        /// </summary>
        internal IFontLogger ActiveLogger
        {
            get { return Logger ?? NullFontLogger.Instance; }
        }

        /// <inheritdoc/>
        public void OnFontEmbedding(Func<FontEmbeddingInfo, FontEmbeddingDecision> callback)
        {
            _onFontEmbedding = callback;
        }

        /// <summary>
        /// Returns the registered embedding-decision callback, or null if none is configured.
        /// Consumed by the font engine when resolving how a font should be embedded.
        /// </summary>
        internal Func<FontEmbeddingInfo, FontEmbeddingDecision> GetEmbeddingCallback()
        {
            return _onFontEmbedding;
        }

        /// <inheritdoc/>
        public IDictionary<string, string[]> FontFallbacks
        {
            get { return _fontFallbacks; }
        }

        /// <inheritdoc/>
        public MetricsFallbackMode MetricsFallback { get; set; }

        /// <inheritdoc/>
        public void SetScriptFallback(UnicodeScript script, params string[] fallbackFontNames)
        {
            if (fallbackFontNames == null)
            {
                _scriptFallbacks[script] = new string[0];
                return;
            }

            // Copy to insulate against caller mutating the array after the call.
            var copy = new string[fallbackFontNames.Length];
            Array.Copy(fallbackFontNames, copy, fallbackFontNames.Length);
            _scriptFallbacks[script] = copy;
        }

        /// <inheritdoc/>
        public void Reset()
        {
            _fontDirectories.Clear();
            SearchSystemDirectories = true;
            FontResolver = null;
            _fontFallbacks.Clear();
            _scriptFallbacks.Clear();
            MetricsFallback = MetricsFallbackMode.WhenFontMissing;
            ApplyDefaultScriptFallbacks();
            _webFontSubstitutions.Clear();
            ApplyDefaultWebFontSubstitutions();
            Logger = null;
        }

        // -----------------------------------------------------------------------------------------
        // Internal API — consumed by DefaultFontResolver and DefaultFontProvider
        // in the same assembly.
        // -----------------------------------------------------------------------------------------

        /// <summary>
        /// Returns the user-configured fallback chain for the given font name, or null if none
        /// is configured. Case-insensitive lookup.
        /// </summary>
        internal string[] GetFallbacks(string fontName)
        {
            string[] result;
            return _fontFallbacks.TryGetValue(fontName, out result) ? result : null;
        }

        /// <summary>
        /// Returns the configured fallback chain for the given Unicode script, or null if
        /// none is configured. A returned empty array means fallback is explicitly disabled
        /// for the script.
        /// </summary>
        internal string[] GetScriptFallback(UnicodeScript script)
        {
            string[] result;
            return _scriptFallbacks.TryGetValue(script, out result) ? result : null;
        }

        // -----------------------------------------------------------------------------------------
        // Default per-script chains
        //
        // These cover the scripts most likely to appear in Office documents. Each chain prefers
        // platform-native fonts first (Windows / macOS), then Noto as a Linux / open-source
        // fallback. Chains stay within a single language family — falling back from Japanese
        // to Chinese, or vice versa, would render incorrect glyph forms for shared CJK
        // ideographs.
        //
        // Emoji and Math are intentionally NOT in this table. They are served by EPPlus's
        // bundled Noto Emoji and Noto Math fonts and are routed before per-script lookup.
        // Symbol is in the table. Its chain is walked after the bundled fonts, which cover most
        // arrows and symbols, except for box drawing and block elements: the bundled fonts have
        // only a few of those, so the chain is asked first for them and a frame is not mixed.
        // -----------------------------------------------------------------------------------------

        private void ApplyDefaultScriptFallbacks()
        {
            _scriptFallbacks[UnicodeScript.Han] = new[]
            {
                "Microsoft YaHei", "SimSun", "Noto Sans CJK SC", "PingFang SC"
            };

            _scriptFallbacks[UnicodeScript.Hiragana] = new[]
            {
                "Yu Gothic", "MS Gothic", "Meiryo", "Noto Sans CJK JP"
            };

            _scriptFallbacks[UnicodeScript.Katakana] = new[]
            {
                "Yu Gothic", "MS Gothic", "Meiryo", "Noto Sans CJK JP"
            };

            _scriptFallbacks[UnicodeScript.Hangul] = new[]
            {
                "Malgun Gothic", "Gulim", "Noto Sans CJK KR"
            };

            _scriptFallbacks[UnicodeScript.Arabic] = new[]
            {
                "Segoe UI", "Tahoma", "Arial", "Noto Sans Arabic"
            };

            _scriptFallbacks[UnicodeScript.Hebrew] = new[]
            {
                "Segoe UI", "Tahoma", "Arial", "Noto Sans Hebrew"
            };

            _scriptFallbacks[UnicodeScript.Thai] = new[]
            {
                "Tahoma", "Leelawadee UI", "Noto Sans Thai"
            };

            _scriptFallbacks[UnicodeScript.Devanagari] = new[]
            {
                "Mangal", "Nirmala UI", "Noto Sans Devanagari"
            };

            _scriptFallbacks[UnicodeScript.Symbol] = new[]
            {
                "Segoe UI Symbol", "DejaVu Sans", "Noto Sans Symbols 2"
            };
        }

        private readonly Dictionary<string, string> _webFontSubstitutions =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);



        /// <inheritdoc/>
        public IDictionary<string, string> WebFontSubstitutions
        {
            get { return _webFontSubstitutions; }
        }

        /// <summary>
        /// Office cloud fonts are delivered through Office's font service and cached per user, never
        /// installed system-wide. Browsers cannot see them, even on machines where Office has them.
        /// Substitutes are fonts shipped with Windows or Office that EPPlus has serialized metrics
        /// for, most with metric-compatible open alternatives (Calibri/Carlito, Cambria/Caladea,
        /// Arial/Liberation Sans, Segoe UI/Selawik), so server-side measurement stays reproducible.
        /// </summary>
        private void ApplyDefaultWebFontSubstitutions()
        {
            _webFontSubstitutions["Aptos"] = "Arial";
            _webFontSubstitutions["Aptos Narrow"] = "Calibri";
            _webFontSubstitutions["Aptos Display"] = "Arial";
            _webFontSubstitutions["Aptos Light"] = "Arial";
            _webFontSubstitutions["Aptos SemiBold"] = "Arial";
            _webFontSubstitutions["Aptos ExtraBold"] = "Arial";
            _webFontSubstitutions["Aptos Black"] = "Arial Black";
            _webFontSubstitutions["Aptos Serif"] = "Cambria";
            _webFontSubstitutions["Aptos Mono"] = "Consolas";
            _webFontSubstitutions["Grandview"] = "Calibri";
            _webFontSubstitutions["Seaford"] = "Segoe UI";
            _webFontSubstitutions["Tenorite"] = "Segoe UI";
            _webFontSubstitutions["Bierstadt"] = "Arial";
            _webFontSubstitutions["Skeena"] = "Segoe UI";
            _webFontSubstitutions["Arial Nova"] = "Arial";
            _webFontSubstitutions["Georgia Pro"] = "Georgia";
            _webFontSubstitutions["Verdana Pro"] = "Verdana";
            _webFontSubstitutions["Gill Sans Nova"] = "Gill Sans MT";
            _webFontSubstitutions["Rockwell Nova"] = "Rockwell";
            _webFontSubstitutions["Neue Haas Grotesk Text Pro"] = "Arial";
            _webFontSubstitutions["Avenir Next LT Pro"] = "Segoe UI";
        }
    }
}