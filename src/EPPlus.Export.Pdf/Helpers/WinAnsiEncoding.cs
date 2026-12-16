/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  27/11/2025         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using System.Collections.Generic;

namespace EPPlus.Export.Pdf.Helpers
{
    /// <summary>
    /// Maps Unicode code points to their WinAnsiEncoding (CP1252) byte, for the non-embedded
    /// simple-font path. Must stay in step with the /Encoding /WinAnsiEncoding the font declares.
    /// </summary>
    internal static class WinAnsiEncoding
    {
        // The CP1252 high block 0x80-0x9F (the only part that isn't a 1:1 Unicode mapping).
        private static readonly Dictionary<char, byte> _high = new Dictionary<char, byte>
        {
            ['\u20AC'] = 0x80,
            ['\u201A'] = 0x82,
            ['\u0192'] = 0x83,
            ['\u201E'] = 0x84,
            ['\u2026'] = 0x85,
            ['\u2020'] = 0x86,
            ['\u2021'] = 0x87,
            ['\u02C6'] = 0x88,
            ['\u2030'] = 0x89,
            ['\u0160'] = 0x8A,
            ['\u2039'] = 0x8B,
            ['\u0152'] = 0x8C,
            ['\u017D'] = 0x8E,
            ['\u2018'] = 0x91,
            ['\u2019'] = 0x92,
            ['\u201C'] = 0x93,
            ['\u201D'] = 0x94,
            ['\u2022'] = 0x95,
            ['\u2013'] = 0x96,
            ['\u2014'] = 0x97,
            ['\u02DC'] = 0x98,
            ['\u2122'] = 0x99,
            ['\u0161'] = 0x9A,
            ['\u203A'] = 0x9B,
            ['\u0153'] = 0x9C,
            ['\u017E'] = 0x9E,
            ['\u0178'] = 0x9F,
        };

        internal static bool TryGetCode(char c, out byte code)
        {
            if (c <= 0x7E && c >= 0x20) { code = (byte)c; return true; }   // ASCII printable
            if (c >= 0xA0 && c <= 0xFF) { code = (byte)c; return true; }   // Latin-1 upper = 1:1
            return _high.TryGetValue(c, out code);
        }

        internal static bool CanEncode(char c) => TryGetCode(c, out _);
    }
}