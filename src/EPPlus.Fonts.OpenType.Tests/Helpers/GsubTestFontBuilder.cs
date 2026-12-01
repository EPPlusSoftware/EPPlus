/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Helper that gives a test font a crafted GSUB table
 *************************************************************************************************/
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.Text;

namespace EPPlus.Fonts.OpenType.Tests
{
    /// <summary>
    /// Builds test fonts whose GSUB table is replaced by a crafted one, appended to the end of the
    /// font file so it can be as large as needed.
    /// </summary>
    internal static class GsubTestFontBuilder
    {
        private static void WriteUInt16(byte[] b, int pos, int v)
        {
            b[pos] = (byte)(v >> 8);
            b[pos + 1] = (byte)v;
        }

        private static void WriteUInt32(byte[] b, int pos, uint v)
        {
            b[pos] = (byte)(v >> 24);
            b[pos + 1] = (byte)(v >> 16);
            b[pos + 2] = (byte)(v >> 8);
            b[pos + 3] = (byte)v;
        }

        /// <summary>Returns the position of the table record with the given tag in the table directory.</summary>
        internal static int RecordPosition(byte[] font, string tag)
        {
            int numTables = (font[4] << 8) | font[5];
            for (int i = 0; i < numTables; i++)
            {
                int record = 12 + i * 16;
                if (Encoding.ASCII.GetString(font, record, 4) == tag)
                    return record;
            }
            throw new AssertFailedException("Table " + tag + " not found");
        }

        /// <summary>
        /// Returns a copy of <paramref name="font"/> whose GSUB is one Multiple Substitution lookup that
        /// replaces the glyph for <paramref name="trigger"/> with <paramref name="sequence"/>. The new
        /// GSUB has no ScriptList or FeatureList and is appended to the end of the file.
        /// </summary>
        internal static byte[] AppendMultipleSubst(byte[] font, char trigger, ushort[] sequence)
        {
            Assert.IsTrue(new OpenTypeFont(font).CmapTable.TryGetGlyphId(trigger, out ushort triggerGlyph));

            int gsub = (font.Length + 3) & ~3;
            int length = 36 + 2 + 2 * sequence.Length;
            var bytes = new byte[gsub + length];
            Array.Copy(font, bytes, font.Length);

            int record = RecordPosition(bytes, "GSUB");
            WriteUInt32(bytes, record + 8, (uint)gsub);
            WriteUInt32(bytes, record + 12, (uint)length);

            // GSUB header: version 1.0, no ScriptList or FeatureList, LookupList at 10
            WriteUInt16(bytes, gsub, 1);
            WriteUInt16(bytes, gsub + 8, 10);
            // LookupList (10): one lookup at +4
            WriteUInt16(bytes, gsub + 10, 1);
            WriteUInt16(bytes, gsub + 12, 4);
            // Lookup (14): type 2 (Multiple Substitution), one subtable at +8
            WriteUInt16(bytes, gsub + 14, 2);
            WriteUInt16(bytes, gsub + 18, 1);
            WriteUInt16(bytes, gsub + 20, 8);
            // MultipleSubst format 1 (22): coverage at +8, one sequence at +14
            WriteUInt16(bytes, gsub + 22, 1);
            WriteUInt16(bytes, gsub + 24, 8);
            WriteUInt16(bytes, gsub + 26, 1);
            WriteUInt16(bytes, gsub + 28, 14);
            // Coverage format 1 (30): the trigger glyph
            WriteUInt16(bytes, gsub + 30, 1);
            WriteUInt16(bytes, gsub + 32, 1);
            WriteUInt16(bytes, gsub + 34, triggerGlyph);
            // Sequence (36)
            WriteUInt16(bytes, gsub + 36, sequence.Length);
            for (int i = 0; i < sequence.Length; i++)
                WriteUInt16(bytes, gsub + 38 + 2 * i, sequence[i]);

            return bytes;
        }
    }
}
