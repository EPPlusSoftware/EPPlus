/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  02/27/2026         EPPlus Software AB           Initial implementation
  05/06/2026         EPPlus Software AB           Property-based transactional configuration
  05/20/2026         EPPlus Software AB           Added per-script glyph fallback configuration
  10/08/2026         EPPlus Software AB           Added Logger for font and glyph selection diagnostics
  12/09/2026         EPPlus Software AB           Documented Symbol lookup order
 *************************************************************************************************/
using System;
using System.Collections.Generic;

namespace OfficeOpenXml.Interfaces.Fonts
{
    /// <summary>
    /// Per-workbook font configuration for EPPlus.
    /// Accessed via <c>ExcelWorkbook.ConfigureFonts(Action&lt;IEpplusFontConfiguration&gt;)</c>.
    /// Changes made inside a ConfigureFonts callback are applied as a single transaction —
    /// when the callback returns, the font resolver is rebuilt and the workbook's font caches are cleared.
    /// </summary>
    public interface IEpplusFontConfiguration
    {
        /// <summary>
        /// Additional directories to search for font files, beyond the system font directories.
        /// Mutate this list inside a Configure callback to add or remove search paths.
        /// </summary>
        IList<string> FontDirectories { get; }

        /// <summary>
        /// Whether the operating system's standard font directories should be searched.
        /// Defaults to <c>true</c>. Set to <c>false</c> to restrict font resolution to the
        /// directories listed in <see cref="FontDirectories"/>.
        /// </summary>
        bool SearchSystemDirectories { get; set; }

        /// <summary>
        /// The font resolver responsible for producing raw TTF/OTF bytes for a requested font.
        /// Set this to replace the default resolver entirely. When a custom resolver is set,
        /// the EPPlus built-in fallback chains and Archivo Narrow ultimate fallback are bypassed —
        /// the resolver is fully responsible for handling missing fonts.
        /// </summary>
        IFontResolver FontResolver { get; set; }

        /// <summary>
        /// User-defined font-name fallback chains.
        /// Each entry maps a font name to an ordered list of fallbacks to try when the primary
        /// is unavailable. Mutate this dictionary inside a Configure callback to add or remove
        /// chains. User chains are tried before the EPPlus built-in fallback chains.
        /// </summary>
        IDictionary<string, string[]> FontFallbacks { get; }

        /// <summary>
        /// Replaces the per-script glyph fallback chain for the given Unicode script.
        /// When the primary font (and any font-level fallbacks) lack a glyph for a character
        /// that belongs to <paramref name="script"/>, EPPlus walks this chain in order and
        /// uses the first font that contains the glyph.
        ///
        /// Setting a chain via this method fully replaces the built-in default for that script.
        /// The caller becomes responsible for providing a complete chain — there is no merge
        /// with the default. Pass an empty array to disable fallback for the script entirely.
        ///
        /// Note: Emoji and Math glyphs are always served by EPPlus's bundled Noto Emoji and
        /// Noto Math fonts respectively, regardless of this configuration. Symbol glyphs are looked
        /// up in those bundled fonts first, and the configured Symbol chain is used for the rest.
        /// Box drawing and block elements are the exception: they ask the Symbol chain first,
        /// since the bundled fonts have only a few of them and a frame should not mix fonts.
        /// </summary>
        /// <param name="script">The Unicode script to configure.</param>
        /// <param name="fallbackFontNames">Ordered list of font names to try.</param>
        void SetScriptFallback(UnicodeScript script, params string[] fallbackFontNames);

        /// <summary>
        /// Whether text measurement may fall back to serialized font metrics when the requested
        /// font is not available as a font file. Defaults to
        /// <see cref="MetricsFallbackMode.WhenFontMissing"/>.
        ///
        /// Measurement and line breaking only. Rendering and font embedding always require a real
        /// font file, so PDF export is unaffected by this setting.
        /// </summary>
        MetricsFallbackMode MetricsFallback { get; set; }

        /// <summary>
        /// Restores all settings to factory defaults:
        /// <list type="bullet">
        ///   <item>Clears <see cref="FontDirectories"/>.</item>
        ///   <item>Sets <see cref="SearchSystemDirectories"/> to <c>true</c>.</item>
        ///   <item>Restores the default <see cref="FontResolver"/> (with Archivo Narrow built-in fallback).</item>
        ///   <item>Clears <see cref="FontFallbacks"/>.</item>
        ///   <item>Restores the default per-script glyph fallback chains.</item>
        ///   <item>Restores <see cref="MetricsFallback"/> and <see cref="WebFontSubstitutions"/> to their defaults.</item>
        ///   <item>Sets <see cref="Logger"/> to <c>null</c>.</item>
        /// </list>
        /// </summary>
        void Reset();

        /// <summary>
        /// Registers a callback invoked for each font that is about to be embedded, letting the
        /// caller override how EPPlus handles the font's declared embedding restriction (fsType)
        /// and, for web output, its licence.
        /// Return <see cref="FontEmbeddingDecision.Default"/> to keep EPPlus's standard behaviour.
        /// </summary>
        /// <remarks>
        /// A font may declare that it must not be embedded (Restricted License) or must not be
        /// subsetted. By returning <see cref="FontEmbeddingDecision.Subset"/> or
        /// <see cref="FontEmbeddingDecision.EmbedWhole"/>, the caller asserts they hold the rights
        /// to do so; EPPlus cannot verify any licence the caller may have obtained from the font's
        /// owner. Only one callback is active; a later call replaces the earlier one.
        /// <para>
        /// The callback is called for every output that embeds fonts: PDF export
        /// (<see cref="FontRenderTarget.Document"/>) and SVG export (<see cref="FontRenderTarget.Web"/>),
        /// where a subset is delivered to browsers as a web font. Many font licences permit embedding
        /// in documents but not use as a web font, so check <see cref="FontEmbeddingInfo.Target"/>
        /// before returning <see cref="FontEmbeddingDecision.Subset"/>.
        /// </para>
        /// <para>
        /// For web output the default policy subsets only fonts whose fsType permits it and that name
        /// an open licence (<see cref="FontEmbeddingInfo.HasOpenLicense"/>). Text in another font is
        /// measured and drawn with the first font of its fallback chain that may be embedded, or with the
        /// bundled Archivo Narrow. <see cref="FontEmbeddingDecision.EmbedWhole"/> is not supported for
        /// web output, and such a font is referenced by name.
        /// </para>
        /// <para>
        /// Fonts bundled with EPPlus are always subsetted, and the callback is not called for them.
        /// The callback may be called many times for the same font, for instance once per exported
        /// drawing, so it should be fast and free of side effects.
        /// </para>
        /// </remarks>
        /// <example>
        /// Embed commercial fonts in PDF export only, and leave web output to the default policy:
        /// <code>
        /// cfg.OnFontEmbedding(info => info.Target == FontRenderTarget.Document
        ///     ? FontEmbeddingDecision.Subset
        ///     : FontEmbeddingDecision.Default);
        /// </code>
        /// </example>
        void OnFontEmbedding(Func<FontEmbeddingInfo, FontEmbeddingDecision> callback);

        /// <summary>
        /// Font substitutions applied when laying out text for <see cref="FontRenderTarget.Web"/>.
        /// The substitute is used both for measurement and in the output, so the browser renders with
        /// the same font the text was measured with. Pre-populated with Office cloud fonts, which are
        /// never installed system-wide and therefore not visible to browsers. Lookup is case-insensitive.
        /// Set a value to null or an empty string to keep the original font.
        /// </summary>
        IDictionary<string, string> WebFontSubstitutions { get; }

        /// <summary>
        /// Receives diagnostic events that explain which fonts are chosen and why: font-level
        /// fallbacks, script and glyph fallbacks, glyphs that no font can supply, metrics-based
        /// measurement and embedding decisions. Defaults to <c>null</c>, which disables logging.
        /// </summary>
        /// <remarks>
        /// The logger is read each time a decision is made, so it can be set or replaced at any
        /// time. Fonts that are already cached are not resolved again, so set it inside the
        /// ConfigureFonts callback to get the complete picture. The logger is called from
        /// whichever thread triggers the work and must be thread-safe; an exception it throws is
        /// swallowed. EPPlus never disposes a logger — a logger the caller creates is the
        /// caller's to clean up.
        ///
        /// <see cref="OfficeOpenXml.Interfaces.Fonts.FontLogSeverity.Debug"/> events can be
        /// numerous. Use <see cref="IFontLogger.IsEnabled"/> to filter them out.
        /// </remarks>
        IFontLogger Logger { get; set; }
    }

}