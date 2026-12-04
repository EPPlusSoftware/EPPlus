/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/04/2026         EPPlus Software AB           Cache keys without string concatenation
 *************************************************************************************************/
using System;

namespace EPPlus.Fonts.OpenType.TextShaping
{
    /// <summary>
    /// Cache key for data resolved per script and language system, optionally per feature tag.
    /// Replaces keys built by string concatenation, which allocated a string on every shaping
    /// call (and in kerning, on every glyph pair not yet cached). Null and empty are treated as
    /// the same value, as the concatenated keys did.
    /// </summary>
    internal struct ScriptLanguageKey : IEquatable<ScriptLanguageKey>
    {
        private readonly string _feature;
        private readonly string _script;
        private readonly string _language;

        internal ScriptLanguageKey(string script, string language)
            : this(null, script, language)
        {
        }

        internal ScriptLanguageKey(string feature, string script, string language)
        {
            _feature = feature ?? string.Empty;
            _script = script ?? string.Empty;
            _language = language ?? string.Empty;
        }

        public bool Equals(ScriptLanguageKey other)
        {
            return string.Equals(_feature, other._feature, StringComparison.Ordinal)
                && string.Equals(_script, other._script, StringComparison.Ordinal)
                && string.Equals(_language, other._language, StringComparison.Ordinal);
        }

        public override bool Equals(object obj)
        {
            return obj is ScriptLanguageKey && Equals((ScriptLanguageKey)obj);
        }

        public override int GetHashCode()
        {
            unchecked
            {
                int hash = StringComparer.Ordinal.GetHashCode(_feature);
                hash = hash * 31 + StringComparer.Ordinal.GetHashCode(_script);
                return hash * 31 + StringComparer.Ordinal.GetHashCode(_language);
            }
        }
    }
}
