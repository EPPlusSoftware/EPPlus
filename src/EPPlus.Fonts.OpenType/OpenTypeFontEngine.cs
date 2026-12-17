/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  05/13/2026         EPPlus Software AB           Per-instance font engine. Replaces static OpenTypeFonts.
  09/02/2026         EPPlus Software AB           Extracted FontStore and ShaperCache; added measurement shaper
  10/08/2026         EPPlus Software AB           Font logging; replaced Debug.WriteLine in ResolveEmbeddingDecision
  12/02/2026         EPPlus Software AB           Dispose releases cached shapers on all threads
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.FontCache;
using EPPlus.Fonts.OpenType.FontResolver;
using EPPlus.Fonts.OpenType.Integration;
using EPPlus.Fonts.OpenType.Logging;
using EPPlus.Fonts.OpenType.Scanner;
using EPPlus.Fonts.OpenType.TextShaping;
using EPPlus.Fonts.OpenType.Utils;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Interfaces.Fonts;
using OfficeOpenXml.Interfaces.RichText;
using System;
using System.Collections.Generic;
using System.IO;

namespace EPPlus.Fonts.OpenType
{
    /// <summary>
    /// An OpenType font engine instance. Produces shapers and layout engines, and owns the
    /// configuration, the font store and the shaper cache for its own lifetime. Two engines do
    /// not share parsed fonts and can have different configurations simultaneously.
    ///
    /// Configuration is set at construction time and is immutable for the lifetime of the engine.
    /// To use a different configuration, create a new engine.
    ///
    /// The engine holds the policy for which kind of shaper a request gets; the store and the
    /// cache hold no policy at all.
    /// </summary>
    public class OpenTypeFontEngine : IDisposable
    {
        private readonly EpplusFontConfiguration _configuration;
        private readonly FontStore _fontStore;
        private readonly ShaperCache _shaperCache = new ShaperCache();

        // Web substitutions already reported, so the log carries one line per font rather than
        // one per call. GetFamilyForTarget runs for every measurement. Guarded by _logLock.
        private readonly object _logLock = new object();
        private HashSet<string> _reportedWebSubstitutions;

        // Web resolutions already reported, keyed on font, subfamily and mode. Guarded by _logLock.
        private HashSet<string> _reportedWebResolutions;

        // Whether a font may be embedded in web output, per parsed font, so the OnFontEmbedding
        // callback runs once per font and engine. Guarded by _embeddableLock.
        private readonly object _embeddableLock = new object();
        private readonly Dictionary<OpenTypeFont, bool> _webEmbeddable = new Dictionary<OpenTypeFont, bool>();

        // True when the engine uses DefaultFontResolver. Web resolution walks the fallback chains
        // itself only then; a custom resolver resolves names its own way.
        private readonly bool _usesDefaultResolver;

        private bool _disposed;

        /// <summary>
        /// Creates an engine with default configuration: no extra font directories,
        /// system directories searched, no user fallbacks, default resolver.
        /// </summary>
        public OpenTypeFontEngine()
            : this(null)
        {
        }

        /// <summary>
        /// Creates an engine with the given configuration.
        /// The configure callback runs once during construction and mutates the new
        /// configuration. After the constructor returns, the configuration is fixed.
        /// </summary>
        /// <example>
        /// var engine = new OpenTypeFontEngine(cfg =>
        /// {
        ///     cfg.FontDirectories.Add(@"C:\MyApp\Fonts");
        ///     cfg.SearchSystemDirectories = false;
        ///     cfg.FontFallbacks["Arial"] = new[] { "Helvetica" };
        /// });
        /// </example>
        public OpenTypeFontEngine(Action<IEpplusFontConfiguration> configure)
        {
            _configuration = new EpplusFontConfiguration();

            if (configure != null)
            {
                configure(_configuration);
            }

            // If the user installed a custom resolver, use it as-is. Otherwise build a
            // DefaultFontResolver from the configuration.
            var resolver = _configuration.FontResolver;
            _usesDefaultResolver = resolver == null;
            if (resolver == null)
            {
                resolver = new DefaultFontResolver(
                    fontDirectories: _configuration.FontDirectories,
                    searchSystemDirectories: _configuration.SearchSystemDirectories,
                    config: _configuration);
            }

            _fontStore = new FontStore(resolver, _configuration);
        }

        // -----------------------------------------------------------------------------------------
        // Public API
        // -----------------------------------------------------------------------------------------

        /// <summary>
        /// When true, shaper resolution throws if the requested font cannot be resolved to an
        /// exact match, even though a fallback was found. Default is false: rendering trusts the
        /// fallback chain (which always resolves to at least the embedded font) and never throws.
        /// Set to true only for diagnostics or validation where a missing exact font should
        /// surface as an error.
        ///
        /// It also suppresses the metrics fallback on the measurement path, since silently
        /// substituting serialized metrics would defeat the purpose of the mode.
        /// </summary>
        public bool RequireExactFont { get; set; } = false;

        /// <summary>
        /// The font store backing this engine. Internal: it is how the engine hands an
        /// <see cref="IFontSource"/> to the providers it constructs, and how the public
        /// <see cref="DefaultFontProvider"/> constructor forwards to its internal one.
        /// </summary>
        internal FontStore FontStore
        {
            get { return _fontStore; }
        }

        /// <summary>
        /// The configured logger, or one that is never enabled. Read on each use, so a logger
        /// assigned after construction is picked up.
        /// </summary>
        internal IFontLogger Logger
        {
            get { return _configuration.ActiveLogger; }
        }

        // -----------------------------------------------------------------------------------------
        // Shapers — this is the policy
        // -----------------------------------------------------------------------------------------

        /// <summary>
        /// Gets a <see cref="TextShaper"/> for the given font, reusing a thread-local cached
        /// instance. The underlying OpenTypeFont is shared within this engine (but not between
        /// engines), while each thread gets its own TextShaper to avoid locking.
        /// Returns null if the font cannot be resolved.
        ///
        /// The returned shaper is always backed by a real font file, so its output carries glyph
        /// ids, glyph outlines and font references. Use this when the caller needs glyph data:
        /// PDF export, subsetting, embedding. For measurement and line breaking use
        /// <see cref="GetMeasurementShaper"/> instead.
        /// </summary>
        public TextShaper GetTextShaper(string fontName, FontSubFamily subFamily = FontSubFamily.Regular)
        {
            ThrowIfDisposed();
            if (fontName == null)
                throw new ArgumentNullException("fontName");

            return GetOrCreateRenderingShaper(FontStore.BuildCacheKey(fontName, subFamily), fontName, subFamily);
        }

        /// <summary>
        /// Gets a shaper for measuring text and breaking lines.
        ///
        /// Unlike <see cref="GetTextShaper"/> this may return a shaper that is not backed by a
        /// font file. When the requested font cannot be resolved and font resolution has fallen
        /// all the way through to the embedded last-resort font, the serialized font metrics
        /// (.fmtr) for the requested family are used instead, when they exist. Measuring the
        /// requested family from quantized metrics is closer to the truth than measuring a
        /// different family exactly.
        ///
        /// The returned shaper may have no glyph ids, no kerning and no OpenType layout tables;
        /// see <see cref="ITextShaper.HasGlyphIds"/>. The narrower return type is deliberate — it
        /// exposes no glyph-level API, so a glyph consumer cannot reach for this method by
        /// accident.
        ///
        /// Returns null only when neither a font file nor serialized metrics can be found, which
        /// requires a custom <see cref="IFontResolver"/> that returns null.
        /// </summary>
        public ITextShaper GetMeasurementShaper(string fontName, FontSubFamily subFamily = FontSubFamily.Regular)
        {
            ThrowIfDisposed();
            if (fontName == null)
                throw new ArgumentNullException("fontName");

            var key = FontStore.BuildCacheKey(fontName, subFamily);

            ITextShaper cached;
            if (_shaperCache.TryGetMeasurement(key, out cached))
            {
                return cached;
            }

            var shaper = CreateMeasurementShaper(key, fontName, subFamily);

            // A null result is not cached. It only happens with a custom resolver that gives up,
            // and caching it would make a later change in resolver state unobservable.
            if (shaper != null)
            {
                _shaperCache.AddMeasurement(key, shaper);
            }

            return shaper;
        }

        /// <summary>
        /// Gets a shaper for measuring text in the given font. May return a metrics-only shaper;
        /// see <see cref="GetMeasurementShaper"/>.
        /// </summary>
        public ITextShaper GetShaperForFont(IFontFormatBase font)
        {
            if (font == null)
                throw new ArgumentNullException("font");

            return GetMeasurementShaper(font.Family, font.SubFamily);
        }

        /// <summary>
        /// Gets a shaper for measuring text in the given font. May return a metrics-only shaper;
        /// see <see cref="GetMeasurementShaper"/>.
        /// </summary>
        public ITextShaper GetShaperForFont(MeasurementFont font)
        {
            if (font == null)
                throw new ArgumentNullException("font");

            return GetMeasurementShaper(font.FontFamily, FontSubFamilyConverter.ToSubFamily(font.Style));
        }

        // -----------------------------------------------------------------------------------------
        // Resolution per output kind
        // -----------------------------------------------------------------------------------------

        /// <summary>
        /// Gets a shaper for measuring text, with the font resolved for the given output kind, see
        /// <see cref="FontResolutionMode"/>. <see cref="FontResolutionMode.Default"/> is the same as
        /// <see cref="GetMeasurementShaper(string, FontSubFamily)"/>.
        /// </summary>
        public ITextShaper GetMeasurementShaper(string fontName, FontSubFamily subFamily, FontResolutionMode mode)
        {
            if (mode == FontResolutionMode.Default)
                return GetMeasurementShaper(fontName, subFamily);

            ThrowIfDisposed();
            if (fontName == null)
                throw new ArgumentNullException("fontName");

            // The same name resolves to different fonts per mode, so the mode is part of the key.
            var key = FontStore.BuildCacheKey(fontName, subFamily) + "|" + mode.ToString();

            ITextShaper cached;
            if (_shaperCache.TryGetMeasurement(key, out cached))
                return cached;

            ITextShaper shaper;
            if (RequireExactFont)
            {
                // Diagnostic mode: the exact font or an exception, whatever the output.
                shaper = CreateMeasurementShaper(FontStore.BuildCacheKey(fontName, subFamily), fontName, subFamily);
            }
            else
            {
                var resolution = ResolveWebFont(fontName, subFamily, mode);
                if (resolution.UseMetrics)
                    shaper = resolution.MetricsShaper;
                else if (resolution.Font == null)
                    shaper = null;
                else
                    shaper = CreateShaper(resolution.Font, mode);
            }

            if (shaper != null)
                _shaperCache.AddMeasurement(key, shaper);

            return shaper;
        }

        /// <summary>
        /// Gets a shaper for measuring text in the given font, resolved for the given output kind.
        /// See <see cref="GetMeasurementShaper(string, FontSubFamily, FontResolutionMode)"/>.
        /// </summary>
        public ITextShaper GetShaperForFont(IFontFormatBase font, FontResolutionMode mode)
        {
            if (font == null)
                throw new ArgumentNullException("font");

            return GetMeasurementShaper(font.Family, font.SubFamily, mode);
        }

        /// <summary>
        /// Resolves the font text in the requested family is measured with in web output. See
        /// <see cref="FontResolutionMode.WebByName"/> and <see cref="FontResolutionMode.WebEmbedded"/>.
        /// The web font planner uses this too, so the font it embeds or references is the font the
        /// text was measured with.
        /// </summary>
        internal WebFontResolution ResolveWebFont(string fontName, FontSubFamily subFamily, FontResolutionMode mode)
        {
            ThrowIfDisposed();
            if (fontName == null)
                throw new ArgumentNullException("fontName");

            switch (mode)
            {
                case FontResolutionMode.WebEmbedded:
                    return ResolveEmbeddable(fontName, subFamily);
                case FontResolutionMode.WebByName:
                    return ResolveByName(fontName, subFamily);
                default:
                    throw new ArgumentOutOfRangeException("mode", "Only the web modes are resolved here.");
            }
        }

        /// <summary>
        /// True when the font may be embedded as a subset in web output: it has TrueType outlines
        /// (CFF fonts are not subsetted for web output) and the web embedding policy, or the
        /// OnFontEmbedding callback, decides <see cref="FontEmbeddingDecision.Subset"/>. Decided once
        /// per font and engine, so the callback runs once per font.
        /// </summary>
        internal bool IsWebEmbeddable(OpenTypeFont font)
        {
            if (font == null)
                return false;

            lock (_embeddableLock)
            {
                bool cached;
                if (_webEmbeddable.TryGetValue(font, out cached))
                    return cached;
            }

            bool embeddable;
            var family = font.GetEnglishFontFamilyName();
            if (font.Format != FontFormat.Ttf)
            {
                LogWebEmbedding(family, string.Format(
                    "'{0}' {1} has CFF outlines, which are not subsetted for web output; it is not embedded.",
                    family, font.SubFamily));
                embeddable = false;
            }
            else
            {
                var decision = ResolveEmbeddingDecision(font, FontRenderTarget.Web);
                if (decision == FontEmbeddingDecision.EmbedWhole)
                {
                    LogWebEmbedding(family, string.Format(
                        "'{0}' {1}: EmbedWhole was requested, but whole fonts are never embedded in web output; it is not embedded. Return Subset from OnFontEmbedding to embed it.",
                        family, font.SubFamily));
                }
                embeddable = decision == FontEmbeddingDecision.Subset;
            }

            lock (_embeddableLock)
            {
                _webEmbeddable[font] = embeddable;
            }
            return embeddable;
        }

        /// <summary>
        /// <see cref="FontResolutionMode.WebEmbedded"/>: the first of the requested font and its
        /// fallback chain that is installed and may be embedded, otherwise Archivo Narrow.
        /// </summary>
        private WebFontResolution ResolveEmbeddable(string fontName, FontSubFamily subFamily)
        {
            if (!_usesDefaultResolver)
            {
                // A custom resolver decides which font a name stands for, including its fallbacks.
                var resolved = _fontStore.LoadFont(fontName, subFamily, false);
                if (resolved != null && IsWebEmbeddable(resolved))
                    return new WebFontResolution(resolved, null);

                LogWebResolution(fontName, subFamily, FontResolutionMode.WebEmbedded, LastResortFamilyName,
                    "the font the resolver returned may not be embedded in web output");
                return new WebFontResolution(EmbeddedFonts.LoadArchivoNarrow(subFamily), null);
            }

            if (IsInstalled(fontName, subFamily))
            {
                var requested = _fontStore.LoadFont(fontName, subFamily, false);
                if (requested != null && IsWebEmbeddable(requested))
                    return new WebFontResolution(requested, null);
            }

            // Metric-compatible fonts first, then the others, each group in chain order.
            foreach (var metricCompatible in new[] { true, false })
            {
                foreach (var candidate in GetFallbackCandidates(fontName))
                {
                    if (candidate.MetricCompatible != metricCompatible || !IsInstalled(candidate.Name, subFamily))
                        continue;

                    var font = _fontStore.LoadFont(candidate.Name, subFamily, false);
                    if (font != null && IsWebEmbeddable(font))
                    {
                        LogWebResolution(fontName, subFamily, FontResolutionMode.WebEmbedded, candidate.Name,
                            "the first font of its fallback chain that is installed and may be embedded in web output");
                        return new WebFontResolution(font, null);
                    }
                }
            }

            LogWebResolution(fontName, subFamily, FontResolutionMode.WebEmbedded, LastResortFamilyName,
                "neither it nor a font of its fallback chain is installed and may be embedded in web output");
            return new WebFontResolution(LoadLastResort(subFamily), null);
        }

        /// <summary>
        /// <see cref="FontResolutionMode.WebByName"/>: the requested font, then the metric-compatible
        /// fonts of its chain, then its serialized metrics, then the other fonts of its chain, then
        /// Archivo Narrow.
        /// </summary>
        private WebFontResolution ResolveByName(string fontName, FontSubFamily subFamily)
        {
            var fallbackMode = _configuration.MetricsFallback;
            ITextShaper metrics;

            if (fallbackMode == MetricsFallbackMode.Always && TryCreateMetricsShaper(fontName, subFamily, out metrics))
            {
                LogMetricsUsed(fontName, subFamily, "MetricsFallback is set to Always");
                return new WebFontResolution(_fontStore.LoadFont(fontName, subFamily, false), metrics);
            }

            if (!_usesDefaultResolver)
            {
                // A custom resolver resolves the chain itself; the metrics are used where resolution
                // gives up, as for documents.
                var resolved = _fontStore.LoadFont(fontName, subFamily, false);
                if (fallbackMode != MetricsFallbackMode.Disabled
                    && ResolvedToLastResort(fontName, resolved)
                    && TryCreateMetricsShaper(fontName, subFamily, out metrics))
                {
                    LogMetricsUsed(fontName, subFamily, "the font resolver returned no font or the last-resort font");
                    return new WebFontResolution(resolved, metrics);
                }
                return new WebFontResolution(resolved, null);
            }

            if (IsInstalled(fontName, subFamily))
                return new WebFontResolution(_fontStore.LoadFont(fontName, subFamily, false), null);

            var candidates = GetFallbackCandidates(fontName);
            foreach (var candidate in candidates)
            {
                if (candidate.MetricCompatible && IsInstalled(candidate.Name, subFamily))
                {
                    LogWebResolution(fontName, subFamily, FontResolutionMode.WebByName, candidate.Name,
                        "the first metric-compatible font of its fallback chain that is installed");
                    return new WebFontResolution(_fontStore.LoadFont(candidate.Name, subFamily, false), null);
                }
            }

            // The font the text is drawn with in the measurement, or, with metrics, the font code
            // points are routed with.
            OpenTypeFont font = null;
            string fontReason = null;
            foreach (var candidate in candidates)
            {
                if (!candidate.MetricCompatible && IsInstalled(candidate.Name, subFamily))
                {
                    font = _fontStore.LoadFont(candidate.Name, subFamily, false);
                    if (font != null)
                    {
                        fontReason = candidate.Name;
                        break;
                    }
                }
            }
            if (font == null)
                font = LoadLastResort(subFamily);

            if (fallbackMode != MetricsFallbackMode.Disabled && TryCreateMetricsShaper(fontName, subFamily, out metrics))
            {
                LogMetricsUsed(fontName, subFamily, "neither it nor a metric-compatible font of its fallback chain is installed");
                return new WebFontResolution(font, metrics);
            }

            LogWebResolution(fontName, subFamily, FontResolutionMode.WebByName, fontReason ?? LastResortFamilyName,
                fontReason != null
                    ? "it has no serialized metrics, and this is the first font of its fallback chain that is installed"
                    : "it has no serialized metrics, and no font of its fallback chain is installed");
            return new WebFontResolution(font, null);
        }

        private const string LastResortFamilyName = "Archivo Narrow";

        private bool IsInstalled(string fontName, FontSubFamily subFamily)
        {
            return _fontStore.GetFontAvailability(fontName, subFamily) == FontAvailability.Exact;
        }

        /// <summary>
        /// Archivo Narrow through the store, so it is the instance every other load of it shares.
        /// </summary>
        private OpenTypeFont LoadLastResort(FontSubFamily subFamily)
        {
            return _fontStore.LoadFont(LastResortFamilyName, subFamily, false) ?? EmbeddedFonts.LoadArchivoNarrow(subFamily);
        }

        private static bool TryCreateMetricsShaper(string fontName, FontSubFamily subFamily, out ITextShaper shaper)
        {
            GenericFontTextShaper metricsShaper;
            if (GenericFontTextShaper.TryCreate(fontName, FontSubFamilyConverter.ToStyles(subFamily), out metricsShaper))
            {
                shaper = metricsShaper;
                return true;
            }
            shaper = null;
            return false;
        }

        /// <summary>
        /// The fallback chain of a font (<see cref="GetFallbackChain"/>) with each entry marked as
        /// metric-compatible or not. Entries of the user-configured chain count as metric-compatible:
        /// the user chose them for the font, so they are used before its serialized metrics, as they
        /// always were.
        /// </summary>
        private List<FallbackCandidate> GetFallbackCandidates(string fontName)
        {
            var result = new List<FallbackCandidate>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { fontName };

            var user = _configuration.GetFallbacks(fontName);
            if (user != null)
            {
                foreach (var name in user)
                {
                    if (!string.IsNullOrEmpty(name) && seen.Add(name))
                        result.Add(new FallbackCandidate(name, true));
                }
            }

            var builtin = BuiltinFontFallbackChains.GetFallbacks(fontName);
            if (builtin != null)
            {
                foreach (var name in builtin)
                {
                    if (!string.IsNullOrEmpty(name) && seen.Add(name))
                        result.Add(new FallbackCandidate(name, MetricCompatibleFonts.IsMetricCompatible(fontName, name)));
                }
            }

            return result;
        }

        private sealed class FallbackCandidate
        {
            internal FallbackCandidate(string name, bool metricCompatible)
            {
                Name = name;
                MetricCompatible = metricCompatible;
            }

            internal string Name { get; private set; }
            internal bool MetricCompatible { get; private set; }
        }

        // -----------------------------------------------------------------------------------------
        // Layout engines
        //
        // A TextLayoutEngine only ever measures, so all three of these take the measurement path.
        // -----------------------------------------------------------------------------------------

        public TextLayoutEngine GetTextLayoutEngine(string fontName, FontSubFamily subFamily = FontSubFamily.Regular)
        {
            var shaper = GetMeasurementShaper(fontName, subFamily);
            return new TextLayoutEngine(this, shaper);
        }

        public TextLayoutEngine GetTextLayoutEngineForFont(IFontFormatBase font)
        {
            var shaper = GetShaperForFont(font);
            return new TextLayoutEngine(this, shaper);
        }

        public TextLayoutEngine GetTextLayoutEngineForFont(MeasurementFont font)
        {
            var shaper = GetShaperForFont(font);
            return new TextLayoutEngine(this, shaper);
        }

        // -----------------------------------------------------------------------------------------
        // Font queries — delegating to the store
        // -----------------------------------------------------------------------------------------

        /// <summary>
        /// Loads a font by name and subfamily, with thread-safe caching within this engine.
        /// Returns null if the font cannot be resolved.
        /// </summary>
        public OpenTypeFont LoadFont(
            string fontName,
            FontSubFamily subFamily = FontSubFamily.Regular,
            bool ignoreCache = false)
        {
            ThrowIfDisposed();
            return _fontStore.LoadFont(fontName, subFamily, ignoreCache);
        }

        /// <summary>
        /// Checks whether a font is available in this engine's configured font system.
        /// See <see cref="FontStore.GetFontAvailability"/> for the accuracy caveats.
        /// </summary>
        public FontAvailability GetFontAvailability(
            string fontName,
            FontSubFamily subFamily = FontSubFamily.Regular)
        {
            ThrowIfDisposed();
            return _fontStore.GetFontAvailability(fontName, subFamily);
        }

        /// <summary>
        /// Creates an OpenTypeFont directly from raw font bytes.
        /// Font format (TTF/OTF) is detected automatically from the SFNT header.
        /// Independent of engine configuration — consults neither the resolver nor the cache.
        /// </summary>
        public OpenTypeFont GetFromBytes(byte[] bytes)
        {
            if (bytes == null)
                throw new ArgumentNullException("bytes");

            var font = new OpenTypeFont(bytes);
            font.EnsureFullyLoaded();
            FontLog.WriteLoadWarnings(Logger, font, null);
            return font;
        }


        // -----------------------------------------------------------------------------------------
        // Lifecycle
        // -----------------------------------------------------------------------------------------

        /// <summary>
        /// Clears this engine's parsed-font cache, per-font locks, and the calling thread's
        /// shaper cache for this engine. Does not affect scanner-level caches, which are global
        /// and reflect filesystem state rather than engine configuration.
        /// </summary>
        public void ClearFontCache()
        {
            ThrowIfDisposed();

            // Shapers first. Each retained shaper holds a reference to a parsed font, so
            // clearing the fonts first would leave live shapers pointing at fonts that are no
            // longer in the cache and would be re-parsed on the next miss.
            _shaperCache.ClearCurrentThread();
            _fontStore.Clear();
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;

            // Releases this engine's shapers on every thread that used it, not only the
            // disposing thread. Each shaper holds a parsed font.
            _shaperCache.Dispose();

            // Marks the store disposed as well as clearing it, so a DefaultFontProvider that
            // holds the store directly cannot keep loading fonts after this point.
            _fontStore.MarkDisposed();
        }

        private void ThrowIfDisposed()
        {
            if (_disposed)
                throw new ObjectDisposedException("OpenTypeFontEngine");
        }

        internal FontEmbeddingDecision ResolveEmbeddingDecision(OpenTypeFont font)
        {
            return ResolveEmbeddingDecision(font, FontRenderTarget.Document);
        }

        internal FontEmbeddingDecision ResolveEmbeddingDecision(OpenTypeFont font, FontRenderTarget target)
        {
            var logger = Logger;

            var os2 = font.Os2Table;
            var restriction = os2 != null
                ? os2.GetEmbeddingRestriction()
                : FontEmbeddingRestriction.None;
            var permission = os2 != null
                ? os2.GetEmbeddingPermission()
                : FontEmbeddingPermission.Installable;
            var bitmapEmbeddingOnly = os2 != null && os2.IsBitmapEmbeddingOnly();

            var fontName = font.NameTable != null ? font.NameTable.GetFullFontName() : null;
            var hasOpenLicense = font.NameTable != null && font.NameTable.HasOpenLicense();
            var licenseDescription = font.NameTable != null ? font.NameTable.GetLicenseDescription() : null;

            // Bundled fonts (Archivo Narrow, Noto Emoji, Noto Math) are OFL-licensed and may be
            // subsetted for every target.
            if (font.NameTable != null && EmbeddedFonts.IsBundledFamily(font.GetEnglishFontFamilyName()))
            {
                LogEmbedding(logger, FontLogSeverity.Debug, fontName, restriction,
                    FontEmbeddingDecision.Subset, "bundled font");
                return FontEmbeddingDecision.Subset;
            }

            var callback = _configuration.GetEmbeddingCallback();
            if (callback != null)
            {
                var decision = callback(new FontEmbeddingInfo(
                    fontName, restriction, permission, bitmapEmbeddingOnly, target, hasOpenLicense, licenseDescription));
                if (decision != FontEmbeddingDecision.Default)
                {
                    LogEmbedding(logger, FontLogSeverity.Information, fontName, restriction,
                        decision, "decided by the OnFontEmbedding callback");
                    return decision;   // user override wins
                }
            }

            // No callback, or callback returned Default → derive from fsType and the target.
            if (target == FontRenderTarget.Web)
                return ResolveDefaultWebDecision(logger, fontName, restriction, permission, bitmapEmbeddingOnly, hasOpenLicense);

            switch (restriction)
            {
                case FontEmbeddingRestriction.NoEmbedding:
                    if (FontLog.IsEnabled(logger, FontLogSeverity.Error))
                    {
                        FontLog.Write(
                            logger,
                            FontLogSeverity.Error,
                            FontLogEventType.EmbeddingDecision,
                            string.Format(
                                "Embedding '{0}' refused: fsType declares a restricted license and no OnFontEmbedding callback permitted it.",
                                DisplayName(fontName)),
                            fontName,
                            null);
                    }

                    // Default policy: fail loud. User must opt in via the callback.
                    throw new InvalidOperationException(
                        string.Format(
                            "Font '{0}' declares Restricted License embedding (fsType) and may not be embedded. " +
                            "If you hold a licence permitting embedding, return FontEmbeddingDecision.Subset or " +
                            "EmbedWhole from IEpplusFontConfiguration.OnFontEmbedding.",
                            string.IsNullOrWhiteSpace(fontName) ? "(unknown)" : fontName));
                case FontEmbeddingRestriction.NoSubsetting:
                    LogEmbedding(logger, FontLogSeverity.Information, fontName, restriction,
                        FontEmbeddingDecision.EmbedWhole, "fsType forbids subsetting");
                    return FontEmbeddingDecision.EmbedWhole;
                default:
                    LogEmbedding(logger, FontLogSeverity.Information, fontName, restriction,
                        FontEmbeddingDecision.Subset, "default policy");
                    return FontEmbeddingDecision.Subset;
            }
        }

        /// <summary>
        /// Default embedding policy for web output (SVG/HTML), where an embedded font is delivered as a
        /// web font. A font is subsetted only when both hold:
        ///   * its fsType permits embedding of outlines and subsetting, and
        ///   * its name table names an open licence (see <see cref="Tables.Name.NameTable.HasOpenLicense"/>).
        /// fsType Editable means the font may be embedded in documents, not that it may be served as a
        /// web font, so commercial fonts are skipped whatever their fsType. Everything else is skipped,
        /// never thrown on: the fallback chain and the CSS font-family list always provide a replacement,
        /// so a font that may not be embedded is not an error in web output. The OnFontEmbedding callback
        /// can return Subset for any font the caller holds a web font licence for.
        /// </summary>
        private FontEmbeddingDecision ResolveDefaultWebDecision(
            IFontLogger logger,
            string fontName,
            FontEmbeddingRestriction restriction,
            FontEmbeddingPermission permission,
            bool bitmapEmbeddingOnly,
            bool hasOpenLicense)
        {
            string reason = null;
            if (permission == FontEmbeddingPermission.RestrictedLicense)
                reason = "fsType declares a restricted license";
            else if (permission == FontEmbeddingPermission.PreviewAndPrint)
                reason = "fsType permits Preview & Print embedding only";
            else if (bitmapEmbeddingOnly)
                reason = "fsType permits bitmap embedding only, and web output embeds outlines";
            else if (restriction == FontEmbeddingRestriction.NoSubsetting)
                reason = "fsType forbids subsetting, and a whole font is not embedded in web output";
            else if (!hasOpenLicense)
                reason = "the name table names no open licence (nameID 13/14), so the font is treated as commercial";

            if (reason != null)
            {
                LogEmbedding(logger, FontLogSeverity.Information, fontName, restriction,
                    FontEmbeddingDecision.Skip, reason + " (web default policy)");
                return FontEmbeddingDecision.Skip;
            }

            LogEmbedding(logger, FontLogSeverity.Information, fontName, restriction,
                FontEmbeddingDecision.Subset, "web default policy");
            return FontEmbeddingDecision.Subset;
        }

        // -----------------------------------------------------------------------------------------
        // Shaper resolution — policy
        // -----------------------------------------------------------------------------------------

        private TextShaper GetOrCreateRenderingShaper(string key, string fontName, FontSubFamily subFamily)
        {
            TextShaper shaper;
            if (_shaperCache.TryGetRendering(key, out shaper))
            {
                return shaper;
            }

            var font = _fontStore.LoadFont(fontName, subFamily, false);
            if (font == null)
                return null;

            ThrowIfNotExactWhenRequired(fontName, subFamily, font);

            shaper = CreateShaper(font);
            _shaperCache.AddRendering(key, shaper);
            return shaper;
        }

        private ITextShaper CreateMeasurementShaper(string key, string fontName, FontSubFamily subFamily)
        {
            var fallbackMode = _configuration.MetricsFallback;

            // Always: short-circuit before LoadFont so no font file is opened at all. This is
            // what makes measurement reproducible across machines — the result cannot depend on
            // what happens to be installed. RequireExactFont wins, since a diagnostic mode that
            // wants a missing font to throw must not be silenced by a metrics substitution.
            if (fallbackMode == MetricsFallbackMode.Always && !RequireExactFont)
            {
                GenericFontTextShaper alwaysShaper;
                if (GenericFontTextShaper.TryCreate(fontName, FontSubFamilyConverter.ToStyles(subFamily), out alwaysShaper))
                {
                    LogMetricsUsed(fontName, subFamily, "MetricsFallback is set to Always");
                    return alwaysShaper;
                }
                // No metrics for this family. Fall through to normal resolution rather than
                // failing — Always is a preference, not a constraint.
            }

            // If the rendering path already parsed this font on this thread, reuse that shaper.
            // A real font is the better measurement source and the instance is identical.
            TextShaper alreadyParsed;
            if (_shaperCache.TryGetRendering(key, out alreadyParsed))
            {
                return alreadyParsed;
            }

            var font = _fontStore.LoadFont(fontName, subFamily, false);

            if (fallbackMode != MetricsFallbackMode.Disabled
                && !RequireExactFont
                && ResolvedToLastResort(fontName, font))
            {
                GenericFontTextShaper metricsShaper;
                if (GenericFontTextShaper.TryCreate(fontName, FontSubFamilyConverter.ToStyles(subFamily), out metricsShaper))
                {
                    LogMetricsUsed(
                        fontName,
                        subFamily,
                        font == null
                            ? "the font resolver returned no font"
                            : "font resolution ended at the last-resort font " + FontLog.Describe(font));
                    return metricsShaper;
                }
            }

            if (font == null)
                return null;

            ThrowIfNotExactWhenRequired(fontName, subFamily, font);

            var shaper = CreateShaper(font);
            _shaperCache.AddRendering(key, shaper);
            return shaper;
        }

        /// <summary>
        /// Builds the provider and shaper for a parsed font. The provider gets the store rather
        /// than this engine, so nothing the engine creates holds a reference back to it.
        /// </summary>
        private TextShaper CreateShaper(OpenTypeFont font)
        {
            return new TextShaper(new DefaultFontProvider(_fontStore, font));
        }

        /// <summary>
        /// Builds the provider and shaper for a font measured for the given output kind. For
        /// <see cref="FontResolutionMode.WebEmbedded"/> the script fallbacks prefer fonts that may be
        /// embedded in web output, and only use other installed fonts of the chain when none of those
        /// has the glyph. The planner writes such a font by name.
        /// </summary>
        private TextShaper CreateShaper(OpenTypeFont font, FontResolutionMode mode)
        {
            return new TextShaper(CreateFontProvider(font, mode));
        }

        /// <summary>
        /// The font provider a font is measured with for the given output kind, see
        /// <see cref="CreateShaper(OpenTypeFont, FontResolutionMode)"/>. The web font planner routes
        /// code points with it, so they go to the same fonts as in the measurement.
        /// </summary>
        internal DefaultFontProvider CreateFontProvider(OpenTypeFont font, FontResolutionMode mode)
        {
            Func<OpenTypeFont, bool> preferredFallback = null;
            if (mode == FontResolutionMode.WebEmbedded)
                preferredFallback = IsWebEmbeddable;
            return new DefaultFontProvider(_fontStore, font, preferredFallback);
        }

        private void ThrowIfNotExactWhenRequired(string fontName, FontSubFamily subFamily, OpenTypeFont font)
        {
            if (!RequireExactFont)
                return;

            var availability = _fontStore.GetFontAvailability(fontName, subFamily);
            if (availability != FontAvailability.Exact)
            {
                throw new FileNotFoundException(
                    $"Could not find Font: {fontName} {subFamily}. Resolved via fallback to: {font.GetEnglishFontFamilyName()} {font.SubFamily}.");
            }
        }

        /// <summary>
        /// True when font resolution produced the embedded last-resort font for a request that did
        /// not ask for it, or produced nothing at all.
        ///
        /// Deliberately not expressed as GetFontAvailability returning NotFound. That reports only
        /// on the requested family and knows nothing about the user-configured and built-in
        /// fallback chains in DefaultFontResolver, so it reports NotFound even when a
        /// metric-compatible substitute was found and used. A real substitute font is a better
        /// measurement source than quantized metrics, so the metrics fallback must engage only
        /// after those chains are exhausted — that is, at the point resolution gives up and loads
        /// the embedded font.
        /// </summary>
        private static bool ResolvedToLastResort(string requestedFontName, OpenTypeFont resolvedFont)
        {
            // The caller asked for the last-resort font itself and got it. Not a fallback.
            if (IsLastResortFamily(requestedFontName))
                return false;

            // A custom IFontResolver returned null. Nothing was resolved at all.
            if (resolvedFont == null)
                return true;

            return IsLastResortFamily(resolvedFont.GetEnglishFontFamilyName());
        }

        private static bool IsLastResortFamily(string fontName)
        {
            return string.Equals("archivo narrow", fontName, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Returns the font family to use for the given render target. For <see cref="FontRenderTarget.Document"/>
        /// the requested family is always returned unchanged. For <see cref="FontRenderTarget.Web"/> a
        /// configured substitute is returned when one exists. Substitution is a single step and is not chained.
        /// </summary>
        public string GetFamilyForTarget(string fontName, FontRenderTarget target)
        {
            ThrowIfDisposed();
            if (target != FontRenderTarget.Web || string.IsNullOrEmpty(fontName))
                return fontName;

            string substitute;
            if (_configuration.WebFontSubstitutions.TryGetValue(fontName, out substitute)
                && string.IsNullOrEmpty(substitute) == false)
            {
                LogWebSubstitution(fontName, substitute);
                return substitute;
            }
            return fontName;
        }

        /// <summary>
        /// Returns the fallback chain for a font: the user-configured chain
        /// (<see cref="IEpplusFontConfiguration.FontFallbacks"/>) followed by the built-in chain,
        /// in the order the default font resolver tries them. Names are compared case-insensitively
        /// and only the first occurrence is kept. The font itself and the embedded last-resort font
        /// are not included. Returns an empty array when no chain is known for the font.
        ///
        /// The chain lists names only; it does not tell which of them are installed.
        /// </summary>
        public string[] GetFallbackChain(string fontName)
        {
            ThrowIfDisposed();
            if (string.IsNullOrEmpty(fontName))
                return new string[0];

            var result = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { fontName };

            AddChain(result, seen, _configuration.GetFallbacks(fontName));
            AddChain(result, seen, BuiltinFontFallbackChains.GetFallbacks(fontName));

            return result.ToArray();
        }

        private static void AddChain(List<string> result, HashSet<string> seen, string[] chain)
        {
            if (chain == null)
                return;

            foreach (var name in chain)
            {
                if (string.IsNullOrEmpty(name))
                    continue;
                if (seen.Add(name))
                    result.Add(name);
            }
        }

        /// <summary>
        /// Returns the CSS generic family (sans-serif, serif or monospace) of the font that
        /// <see cref="LoadFont"/> resolves for the given name, which is the font text in that
        /// family is measured with. See <see cref="GenericFontFamilyClassifier"/> for the rules.
        /// Returns <see cref="GenericFontFamily.SansSerif"/> when nothing resolves.
        /// </summary>
        public GenericFontFamily GetGenericFamily(string fontName, FontSubFamily subFamily = FontSubFamily.Regular)
        {
            ThrowIfDisposed();
            if (string.IsNullOrEmpty(fontName))
                return GenericFontFamily.SansSerif;

            return GenericFontFamilyClassifier.Classify(LoadFont(fontName, subFamily));
        }

        /// <summary>
        /// The CSS generic family of a font, decided from its name and the names in its fallback
        /// chain, without loading any font: a font that is, or falls back to, a known serif font
        /// (Times, Georgia, Cambria and their clones) is serif, one that is or falls back to a known
        /// monospaced font (Courier, Consolas and their clones) is monospace, anything else is
        /// sans-serif. The result does not depend on the fonts installed, so output that only names
        /// fonts, such as the css of an html export, is the same on every machine.
        /// <see cref="GetGenericFamily"/> classifies the font itself instead.
        /// </summary>
        internal GenericFontFamily GetGenericFamilyByName(string fontName)
        {
            ThrowIfDisposed();
            if (string.IsNullOrEmpty(fontName))
                return GenericFontFamily.SansSerif;

            GenericFontFamily generic;
            if (TryGetGenericFamilyOfKnownFont(fontName, out generic))
                return generic;

            foreach (var fallback in GetFallbackChain(fontName))
            {
                if (TryGetGenericFamilyOfKnownFont(fallback, out generic))
                    return generic;
            }
            return GenericFontFamily.SansSerif;
        }

        private static readonly HashSet<string> _knownSerifFonts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "Times", "Times New Roman", "Tinos", "Liberation Serif", "Nimbus Roman",
            "Georgia", "Gelasio", "Cambria", "Caladea", "DejaVu Serif", "Noto Serif"
        };

        private static readonly HashSet<string> _knownMonospaceFonts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "Courier", "Courier New", "Cousine", "Liberation Mono", "Nimbus Mono PS",
            "Consolas", "Cascadia Mono", "Cascadia Code", "Inconsolata", "Menlo", "DejaVu Sans Mono", "Lucida Console"
        };

        private static bool TryGetGenericFamilyOfKnownFont(string fontName, out GenericFontFamily generic)
        {
            if (_knownMonospaceFonts.Contains(fontName))
            {
                generic = GenericFontFamily.Monospace;
                return true;
            }
            if (_knownSerifFonts.Contains(fontName))
            {
                generic = GenericFontFamily.Serif;
                return true;
            }
            generic = GenericFontFamily.SansSerif;
            return false;
        }

        // -----------------------------------------------------------------------------------------
        // Logging
        // -----------------------------------------------------------------------------------------

        private void LogMetricsUsed(string fontName, FontSubFamily subFamily, string reason)
        {
            var logger = Logger;
            if (!FontLog.IsEnabled(logger, FontLogSeverity.Information))
                return;

            FontLog.Write(
                logger,
                FontLogSeverity.Information,
                FontLogEventType.MeasurementMetricsUsed,
                string.Format(
                    "Font '{0}' {1}: measured from serialized font metrics, not a font file ({2}).",
                    fontName, subFamily, reason),
                fontName,
                null);
        }

        private void LogWebSubstitution(string fontName, string substitute)
        {
            var logger = Logger;
            if (!FontLog.IsEnabled(logger, FontLogSeverity.Debug))
                return;

            lock (_logLock)
            {
                if (_reportedWebSubstitutions == null)
                    _reportedWebSubstitutions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                if (!_reportedWebSubstitutions.Add(fontName))
                    return;
            }

            FontLog.Write(
                logger,
                FontLogSeverity.Debug,
                FontLogEventType.WebFontSubstitution,
                string.Format("Font '{0}' -> '{1}' for the web render target.", fontName, substitute),
                fontName,
                substitute);
        }

        /// <summary>
        /// Reports the font a requested font was resolved to for web output, once per font,
        /// subfamily and mode.
        /// </summary>
        private void LogWebResolution(string fontName, FontSubFamily subFamily, FontResolutionMode mode, string resolvedName, string reason)
        {
            var logger = Logger;
            if (!FontLog.IsEnabled(logger, FontLogSeverity.Information))
                return;

            lock (_logLock)
            {
                if (_reportedWebResolutions == null)
                    _reportedWebResolutions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                if (!_reportedWebResolutions.Add(FontStore.BuildCacheKey(fontName, subFamily) + "|" + mode.ToString()))
                    return;
            }

            FontLog.Write(
                logger,
                FontLogSeverity.Information,
                FontLogEventType.FontFallback,
                string.Format(
                    "Web output ({0}): '{1}' {2} is measured with '{3}': {4}.",
                    mode, fontName, subFamily, resolvedName, reason),
                fontName,
                resolvedName);
        }

        private void LogWebEmbedding(string fontName, string message)
        {
            var logger = Logger;
            if (FontLog.IsEnabled(logger, FontLogSeverity.Information))
                FontLog.Write(logger, FontLogSeverity.Information, FontLogEventType.EmbeddingDecision, message, fontName, null);
        }

        private static void LogEmbedding(
            IFontLogger logger,
            FontLogSeverity severity,
            string fontName,
            FontEmbeddingRestriction restriction,
            FontEmbeddingDecision decision,
            string reason)
        {
            if (!FontLog.IsEnabled(logger, severity))
                return;

            FontLog.Write(
                logger,
                severity,
                FontLogEventType.EmbeddingDecision,
                string.Format(
                    "Embedding '{0}': fsType restriction {1} -> {2} ({3}).",
                    DisplayName(fontName), restriction, decision, reason),
                fontName,
                null);
        }

        private static string DisplayName(string fontName)
        {
            return string.IsNullOrEmpty(fontName) ? "(unknown)" : fontName;
        }
    }
}