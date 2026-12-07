/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  01/15/2025         EPPlus Software AB           Initial implementation
  09/07/2026         EPPlus Software AB           Fold script/language into the cache key
  12/03/2026         EPPlus Software AB           Two-level key and a maximum number of entries
 *************************************************************************************************/
using System;
using System.Collections.Generic;

namespace EPPlus.Fonts.OpenType.TextShaping.Kerning
{
    /// <summary>
    /// Caches kerning values for glyph pairs to avoid repeated lookups.
    ///
    /// Keyed by (leftGlyph, rightGlyph, script, language) rather than just the glyph pair: the
    /// same pair can kern differently depending on which script's GPOS features are active, and a
    /// single cache instance is reused across many Shape() calls that may each specify a different
    /// script. Keying on the glyph pair alone would let a value computed for one script leak into
    /// a lookup for another.
    ///
    /// Stored in two levels: one table per script/language, keyed by the glyph pair packed into a
    /// uint. A lookup allocates nothing, and an entry costs about 20 bytes instead of about 115
    /// for a string key. The cache holds at most <see cref="MaxEntries"/> pairs, so text that
    /// uses a very large number of distinct pairs cannot make it grow without bound.
    /// </summary>
    internal class KerningCache
    {
        /// <summary>
        /// Maximum number of glyph pairs in the cache, about 1.3 MB. When it is full the cache
        /// starts over: values are only recomputed, so results never change. Ordinary text uses a
        /// few thousand distinct pairs.
        /// </summary>
        internal const int MaxEntries = 65536;

        private readonly Dictionary<string, Dictionary<uint, short>> _tables =
            new Dictionary<string, Dictionary<uint, short>>(StringComparer.Ordinal);
        private int _count;

        // The table used by the previous call. All pairs in one Shape call share the same
        // script and language, so the table key is only built when they change.
        private bool _hasLast;
        private string _lastScript;
        private string _lastLanguage;
        private Dictionary<uint, short> _lastTable;

        /// <summary>
        /// Number of glyph pairs in the cache.
        /// </summary>
        internal int Count
        {
            get { return _count; }
        }

        /// <summary>
        /// Tries to get a cached kerning value.
        /// </summary>
        public bool TryGet(ushort leftGlyph, ushort rightGlyph, string script, string language, out short value)
        {
            var table = GetTable(script, language, false);
            if (table == null)
            {
                value = 0;
                return false;
            }
            return table.TryGetValue(PairKey(leftGlyph, rightGlyph), out value);
        }

        /// <summary>
        /// Caches a kerning value.
        /// </summary>
        public void Set(ushort leftGlyph, ushort rightGlyph, string script, string language, short value)
        {
            uint key = PairKey(leftGlyph, rightGlyph);
            var table = GetTable(script, language, true);
            if (table.ContainsKey(key))
            {
                table[key] = value;
                return;
            }

            if (_count >= MaxEntries)
            {
                Clear();
                table = GetTable(script, language, true);
            }
            table.Add(key, value);
            _count++;
        }

        /// <summary>
        /// Clears the cache.
        /// </summary>
        public void Clear()
        {
            _tables.Clear();
            _count = 0;
            _hasLast = false;
            _lastScript = null;
            _lastLanguage = null;
            _lastTable = null;
        }

        private Dictionary<uint, short> GetTable(string script, string language, bool create)
        {
            if (_hasLast
                && string.Equals(script, _lastScript, StringComparison.Ordinal)
                && string.Equals(language, _lastLanguage, StringComparison.Ordinal)
                && (_lastTable != null || !create))
            {
                return _lastTable;
            }

            // A null script or language is the same as an empty one, as it was in the string key.
            string tableKey = (script ?? string.Empty) + "\0" + (language ?? string.Empty);
            Dictionary<uint, short> table;
            if (!_tables.TryGetValue(tableKey, out table) && create)
            {
                table = new Dictionary<uint, short>();
                _tables.Add(tableKey, table);
            }

            _hasLast = true;
            _lastScript = script;
            _lastLanguage = language;
            _lastTable = table;
            return table;
        }

        private static uint PairKey(ushort leftGlyph, ushort rightGlyph)
        {
            return ((uint)leftGlyph << 16) | rightGlyph;
        }
    }
}