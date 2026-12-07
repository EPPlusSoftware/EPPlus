/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  09/02/2026         EPPlus Software AB           Extracted from OpenTypeFontEngine
  12/02/2026         EPPlus Software AB           Per-instance thread-local storage, released on Dispose
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.TextShaping;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Interfaces.Fonts;
using System.Collections.Generic;
using System.Threading;

namespace EPPlus.Fonts.OpenType.FontCache
{
    /// <summary>
    /// Per-thread cache of shapers for one engine. Storage only — it holds no policy and never
    /// decides which kind of shaper a request should get.
    ///
    /// The cache is per-thread because <see cref="TextShaper"/> is stateful per call: font
    /// tracking is reset at the start of every Shape, ShapeLight and ExtractCharWidths, and read
    /// back afterwards through GetUsedFonts. Sharing one instance across threads would interleave
    /// that state.
    ///
    /// Rendering and measurement shapers are kept in separate dictionaries. A measurement request
    /// may store a metrics-only shaper, and a shared dictionary keyed only on font name and
    /// subfamily would let a later rendering request find it.
    ///
    /// The storage is a <see cref="ThreadLocal{T}"/> owned by this instance, not a static
    /// thread-static field. <see cref="Dispose"/> releases the shapers on every thread, and if the
    /// engine is abandoned without Dispose, the ThreadLocal's finalizer does the same. A static
    /// per-thread map kept every engine's shapers, and so its fonts, alive for as long as each
    /// thread lived, which for thread-pool threads is the life of the process.
    /// </summary>
    internal class ShaperCache
    {
        private readonly ThreadLocal<Entries> _entries = new ThreadLocal<Entries>(() => new Entries());

        private class Entries
        {
            internal readonly Dictionary<string, TextShaper> Rendering =
                new Dictionary<string, TextShaper>();

            internal readonly Dictionary<string, ITextShaper> Measurement =
                new Dictionary<string, ITextShaper>();
        }

        internal bool TryGetRendering(string key, out TextShaper shaper)
        {
            return _entries.Value.Rendering.TryGetValue(key, out shaper);
        }

        internal void AddRendering(string key, TextShaper shaper)
        {
            _entries.Value.Rendering[key] = shaper;
        }

        internal bool TryGetMeasurement(string key, out ITextShaper shaper)
        {
            return _entries.Value.Measurement.TryGetValue(key, out shaper);
        }

        internal void AddMeasurement(string key, ITextShaper shaper)
        {
            _entries.Value.Measurement[key] = shaper;
        }

        /// <summary>
        /// Clears this cache for the calling thread only. Shapers cached on other threads are kept:
        /// clearing them while those threads may be using them would not be thread-safe.
        /// </summary>
        internal void ClearCurrentThread()
        {
            if (_entries.IsValueCreated)
                _entries.Value = new Entries();
        }

        /// <summary>
        /// Releases the shapers cached on every thread. Called from the engine's Dispose; the cache
        /// cannot be used afterwards.
        /// </summary>
        internal void Dispose()
        {
            _entries.Dispose();
        }
    }
}