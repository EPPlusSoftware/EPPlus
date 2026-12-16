/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/16/2026         EPPlus Software AB           Font resolution per output kind
 *************************************************************************************************/
using System;
using System.Collections.Generic;

namespace EPPlus.Fonts.OpenType.FontResolver
{
    /// <summary>
    /// The entries of the built-in fallback chains (<see cref="BuiltinFontFallbackChains"/>) that
    /// are metric-compatible with the font they stand in for: every glyph has the same advance
    /// width, so text measured with the fallback is laid out exactly as with the requested font.
    /// The other entries only look similar.
    ///
    /// Only matters for <see cref="FontResolutionMode.WebByName"/>, where a metric-compatible
    /// fallback is preferred to the serialized metrics of the requested font, and the serialized
    /// metrics to a fallback that only looks similar. Only families with serialized metrics need
    /// entries here. Kept out of the generated chain file so a regeneration cannot drop it.
    /// </summary>
    internal static class MetricCompatibleFonts
    {
        private static readonly HashSet<string> _pairs = BuildPairs();

        /// <summary>
        /// True when <paramref name="fallbackName"/> is metric-compatible with <paramref name="fontName"/>.
        /// Names are compared case-insensitively.
        /// </summary>
        internal static bool IsMetricCompatible(string fontName, string fallbackName)
        {
            if (string.IsNullOrEmpty(fontName) || string.IsNullOrEmpty(fallbackName))
                return false;
            return _pairs.Contains(Key(fontName, fallbackName));
        }

        private static string Key(string fontName, string fallbackName)
        {
            return fontName + "|" + fallbackName;
        }

        private static HashSet<string> BuildPairs()
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // Arial / Helvetica clones. Nimbus Sans, Nimbus Roman and Nimbus Mono PS are the URW base35
            // clones of Helvetica, Times and Courier, installed with Ghostscript on most Linux systems.
            AddGroup(set, "Arial", "Arimo", "Liberation Sans", "Helvetica", "Nimbus Sans");
            AddGroup(set, "Arial Narrow", "Liberation Sans Narrow");

            // Times clones.
            AddGroup(set, "Times New Roman", "Tinos", "Liberation Serif", "Times", "Nimbus Roman");

            // Courier clones.
            AddGroup(set, "Courier New", "Cousine", "Liberation Mono", "Courier", "Nimbus Mono PS");

            // ClearType fonts and their Chrome OS / Google Fonts clones.
            AddGroup(set, "Calibri", "Carlito");
            AddGroup(set, "Cambria", "Caladea");
            AddGroup(set, "Georgia", "Gelasio");

            // Microsoft's open replacement for Segoe UI.
            AddGroup(set, "Segoe UI", "Selawik");

            return set;
        }

        /// <summary>
        /// Adds every pair of the fonts, in both directions, as they are all metric-compatible with
        /// each other.
        /// </summary>
        private static void AddGroup(HashSet<string> set, params string[] fonts)
        {
            foreach (var a in fonts)
            {
                foreach (var b in fonts)
                {
                    if (!string.Equals(a, b, StringComparison.OrdinalIgnoreCase))
                        set.Add(Key(a, b));
                }
            }
        }
    }
}
