/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/09/2026         EPPlus Software AB           CFF table: header, Top DICT and charset
 *************************************************************************************************/
using System.Collections.Generic;

namespace EPPlus.Fonts.OpenType.Tables.Cff
{
    /// <summary>
    /// The Top DICT of a CFF font. All offsets are relative to the start of the CFF table.
    /// Only the entries that describe the font's structure are exposed; the other entries are kept
    /// in <see cref="Entries"/>.
    /// </summary>
    public class CffTopDict
    {
        // Operators. Two-byte operators (12 x) are keyed as 1200 + x.
        internal const int OperatorCharset = 15;
        internal const int OperatorCharStrings = 17;
        internal const int OperatorPrivate = 18;
        internal const int OperatorCharstringType = 1206;
        internal const int OperatorRos = 1230;
        internal const int OperatorCidCount = 1234;
        internal const int OperatorFdArray = 1236;
        internal const int OperatorFdSelect = 1237;

        internal CffTopDict(Dictionary<int, double[]> entries)
        {
            Entries = entries;

            double[] ros;
            if (entries.TryGetValue(OperatorRos, out ros) && ros.Length >= 3)
            {
                IsCidKeyed = true;
                RegistrySid = (int)ros[0];
                OrderingSid = (int)ros[1];
                Supplement = (int)ros[2];
            }

            CharsetOffset = GetInt(OperatorCharset, 0, 0);
            CharStringsOffset = GetInt(OperatorCharStrings, 0, 0);
            CharstringType = GetInt(OperatorCharstringType, 0, 2);
            PrivateDictSize = GetInt(OperatorPrivate, 0, 0);
            PrivateDictOffset = GetInt(OperatorPrivate, 1, 0);
            CidCount = GetInt(OperatorCidCount, 0, 8720);
            FdArrayOffset = GetInt(OperatorFdArray, 0, 0);
            FdSelectOffset = GetInt(OperatorFdSelect, 0, 0);
        }

        /// <summary>
        /// All entries of the DICT: the operands of each operator, keyed by operator. A two-byte
        /// operator 12 x is keyed as 1200 + x.
        /// </summary>
        internal Dictionary<int, double[]> Entries { get; }

        /// <summary>
        /// True if the Top DICT starts with ROS, which makes the font CID-keyed.
        /// </summary>
        public bool IsCidKeyed { get; }

        /// <summary>
        /// String ID of the registry of a CID-keyed font, for example "Adobe".
        /// </summary>
        public int RegistrySid { get; }

        /// <summary>
        /// String ID of the character collection (ordering) of a CID-keyed font, for example "Identity".
        /// </summary>
        public int OrderingSid { get; }

        /// <summary>
        /// Supplement number of the character collection of a CID-keyed font.
        /// </summary>
        public int Supplement { get; }

        /// <summary>
        /// Offset of the charset, or 0, 1 or 2 for a predefined charset (see <see cref="CffCharset"/>).
        /// </summary>
        public int CharsetOffset { get; }

        /// <summary>
        /// Offset of the CharStrings INDEX.
        /// </summary>
        public int CharStringsOffset { get; }

        /// <summary>
        /// The charstring format, 2 for Type 2 charstrings.
        /// </summary>
        public int CharstringType { get; }

        /// <summary>
        /// Size of the Private DICT of a font that is not CID-keyed.
        /// </summary>
        public int PrivateDictSize { get; }

        /// <summary>
        /// Offset of the Private DICT of a font that is not CID-keyed.
        /// </summary>
        public int PrivateDictOffset { get; }

        /// <summary>
        /// Number of CIDs in a CID-keyed font.
        /// </summary>
        public int CidCount { get; }

        /// <summary>
        /// Offset of the Font DICT INDEX of a CID-keyed font.
        /// </summary>
        public int FdArrayOffset { get; }

        /// <summary>
        /// Offset of the FDSelect structure of a CID-keyed font.
        /// </summary>
        public int FdSelectOffset { get; }

        private int GetInt(int op, int operandIndex, int defaultValue)
        {
            double[] operands;
            if (Entries.TryGetValue(op, out operands) && operands.Length > operandIndex)
                return (int)operands[operandIndex];
            return defaultValue;
        }
    }
}
