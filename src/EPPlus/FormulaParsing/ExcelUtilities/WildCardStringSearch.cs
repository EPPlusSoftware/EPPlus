/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/14/2026         EPPlus Software AB       Wildcard search without regular expressions
 *************************************************************************************************/
namespace OfficeOpenXml.FormulaParsing.ExcelUtilities
{
    /// <summary>
    /// Finds Excel wildcard patterns in strings without allocating. ? matches any character, * matches any
    /// sequence of characters and ~ escapes the next ?, * or ~. The comparison is case-insensitive.
    /// </summary>
    internal static class WildCardStringSearch
    {
        /// <summary>
        /// Returns true if the pattern contains a character with a wildcard meaning (*, ? or ~).
        /// </summary>
        internal static bool HasWildCards(string pattern)
        {
            return pattern != null && pattern.IndexOfAny(_wildCardChars) >= 0;
        }

        private static readonly char[] _wildCardChars = new char[] { '*', '?', '~' };

        /// <summary>
        /// Returns the zero-based position of the first match of the pattern in the text, starting at startIndex, or -1 if there is no match.
        /// </summary>
        /// <remarks>
        /// The pattern is split into segments at each unescaped *. Every segment has a fixed length, as ? and literal characters
        /// match exactly one character each. The first segment must match at the returned position. Each following segment is
        /// searched for left to right after the previous one, which gives the earliest match without backtracking.
        /// If a following segment is not found, a later start position cannot help, as it only moves that segment's search further right.
        /// </remarks>
        internal static int IndexOf(string text, string pattern, int startIndex)
        {
            var firstSegmentEnd = GetSegmentEnd(pattern, 0);
            for (var position = startIndex; position <= text.Length; position++)
            {
                if (!MatchSegmentAt(text, position, pattern, 0, firstSegmentEnd, out var textPos))
                {
                    continue;
                }
                var segmentStart = firstSegmentEnd;
                while (segmentStart < pattern.Length)
                {
                    segmentStart++; //Skip the *
                    var segmentEnd = GetSegmentEnd(pattern, segmentStart);
                    if (!FindSegment(text, textPos, pattern, segmentStart, segmentEnd, out textPos))
                    {
                        return -1;
                    }
                    segmentStart = segmentEnd;
                }
                return position;
            }
            return -1;
        }

        /// <summary>
        /// Returns the index of the next unescaped * at or after start, or the pattern length if there is none.
        /// </summary>
        private static int GetSegmentEnd(string pattern, int start)
        {
            for (var i = start; i < pattern.Length; i++)
            {
                var c = pattern[i];
                if (c == '~' && IsEscapable(pattern, i + 1))
                {
                    i++;
                }
                else if (c == '*')
                {
                    return i;
                }
            }
            return pattern.Length;
        }

        private static bool FindSegment(string text, int textStart, string pattern, int patternStart, int patternEnd, out int textEnd)
        {
            for (var position = textStart; position <= text.Length; position++)
            {
                if (MatchSegmentAt(text, position, pattern, patternStart, patternEnd, out textEnd))
                {
                    return true;
                }
            }
            textEnd = -1;
            return false;
        }

        private static bool MatchSegmentAt(string text, int textPos, string pattern, int patternStart, int patternEnd, out int textEnd)
        {
            for (var i = patternStart; i < patternEnd; i++)
            {
                if (textPos >= text.Length)
                {
                    textEnd = -1;
                    return false;
                }
                var c = pattern[i];
                if (c == '~' && IsEscapable(pattern, i + 1))
                {
                    c = pattern[++i];
                }
                else if (c == '?')
                {
                    textPos++;
                    continue;
                }
                if (char.ToUpperInvariant(c) != char.ToUpperInvariant(text[textPos]))
                {
                    textEnd = -1;
                    return false;
                }
                textPos++;
            }
            textEnd = textPos;
            return true;
        }

        private static bool IsEscapable(string pattern, int index)
        {
            if (index >= pattern.Length) return false;
            var c = pattern[index];
            return c == '*' || c == '?' || c == '~';
        }
    }
}
