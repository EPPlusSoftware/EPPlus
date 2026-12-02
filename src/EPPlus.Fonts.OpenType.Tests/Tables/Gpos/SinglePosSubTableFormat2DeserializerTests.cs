/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Tests for SinglePos format 2 value record bounds
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Gpos.Data.Lookups.LookupType1;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Collections.Generic;
using System.IO;

namespace EPPlus.Fonts.OpenType.Tests.Tables.Gpos
{
    /// <summary>
    /// Tests that SinglePosSubTableFormat2Deserializer does not allocate one object per empty
    /// ValueRecord (ValueFormat 0), validates the record array against the available data, and
    /// that covered glyphs still get an (empty) adjustment. The subtable bytes are built by hand.
    /// </summary>
    [TestClass]
    public class SinglePosSubTableFormat2DeserializerTests
    {
        private const ushort ValueFormatXAdvance = 0x0004;
        private const int HeaderSize = 8;

        private static void Write(List<byte> bytes, ushort v)
        {
            bytes.Add((byte)(v >> 8));
            bytes.Add((byte)v);
        }

        /// <summary>
        /// Builds a SinglePos format 2 subtable: header, the given record values (one ushort each),
        /// and optionally a format 1 coverage table with the given glyphs.
        /// </summary>
        private static byte[] BuildSubtable(ushort valueFormat, ushort valueCount, short[] values, ushort[]? coverageGlyphs)
        {
            var bytes = new List<byte>();
            ushort coverageOffset = coverageGlyphs == null ? (ushort)0 : (ushort)(HeaderSize + values.Length * 2);

            Write(bytes, 2);                // PosFormat
            Write(bytes, coverageOffset);
            Write(bytes, valueFormat);
            Write(bytes, valueCount);
            foreach (var v in values) Write(bytes, (ushort)v);

            if (coverageGlyphs != null)
            {
                Write(bytes, 1);            // Coverage format 1
                Write(bytes, (ushort)coverageGlyphs.Length);
                foreach (var g in coverageGlyphs) Write(bytes, g);
            }

            return bytes.ToArray();
        }

        private static SinglePosSubTableFormat2 Deserialize(byte[] bytes)
        {
            using var reader = new FontsBinaryReader(new MemoryStream(bytes));
            return new SinglePosSubTableFormat2Deserializer(reader).Deserialize(0);
        }

        [TestMethod]
        [Timeout(5000)]
        public void Deserialize_ZeroValueFormatWithHugeValueCount_DoesNotAllocateRecords()
        {
            var subtable = Deserialize(BuildSubtable(0, 65535, new short[0], null));

            Assert.IsNotNull(subtable);
            Assert.AreEqual((ushort)65535, subtable.ValueCount);
            Assert.AreEqual(0, subtable.Values.Length);
        }

        [TestMethod]
        [Timeout(5000)]
        public void TryGetAdjustment_ZeroValueFormat_CoveredGlyphReturnsEmptyAdjustment()
        {
            var subtable = Deserialize(BuildSubtable(0, 2, new short[0], new ushort[] { 5, 7 }));

            Assert.IsTrue(subtable.TryGetAdjustment(5, out var value));
            Assert.IsNotNull(value);
            Assert.AreEqual((short)0, value.XPlacement);
            Assert.AreEqual((short)0, value.YPlacement);
            Assert.AreEqual((short)0, value.XAdvance);
            Assert.AreEqual((short)0, value.YAdvance);

            Assert.IsTrue(subtable.TryGetAdjustment(7, out _));
            Assert.IsFalse(subtable.TryGetAdjustment(6, out _));
        }

        [TestMethod]
        [Timeout(5000)]
        public void Deserialize_ValueCountExceedingAvailableData_ReturnsNull()
        {
            var subtable = Deserialize(BuildSubtable(ValueFormatXAdvance, 65535, new short[0], null));

            Assert.IsNull(subtable);
        }

        [TestMethod]
        [Timeout(5000)]
        public void Deserialize_ValidRecords_ReadAsBefore()
        {
            var subtable = Deserialize(BuildSubtable(ValueFormatXAdvance, 2, new short[] { 10, 20 }, new ushort[] { 5, 7 }));

            Assert.IsNotNull(subtable);
            Assert.AreEqual(2, subtable.Values.Length);
            Assert.IsTrue(subtable.TryGetAdjustment(5, out var first));
            Assert.AreEqual((short)10, first.XAdvance);
            Assert.IsTrue(subtable.TryGetAdjustment(7, out var second));
            Assert.AreEqual((short)20, second.XAdvance);
            Assert.IsFalse(subtable.TryGetAdjustment(6, out _));
        }
    }
}
