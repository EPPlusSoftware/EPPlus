/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  11/30/2026         EPPlus Software AB           Tests for malformed PairPos format 2 class matrices
  12/04/2026         EPPlus Software AB           Cells with equal values share one record
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Gpos.Data.Lookups.LookupType2;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Collections.Generic;
using System.IO;

namespace EPPlus.Fonts.OpenType.Tests.Tables.Gpos
{
    /// <summary>
    /// Tests that PairPosSubTableFormat2Deserializer validates the class matrix size before
    /// allocating it. The subtable bytes are built by hand so no font file is needed.
    /// </summary>
    [TestClass]
    public class PairPosSubTableFormat2DeserializerTests
    {
        private const ushort ValueFormatXAdvance = 0x0004;

        /// <summary>
        /// Builds a PairPos format 2 header (16 bytes) followed by the given matrix values.
        /// Coverage and ClassDef offsets are 0, so only the header and the matrix are read.
        /// </summary>
        private static byte[] BuildSubtable(ushort valueFormat1, ushort valueFormat2,
            ushort class1Count, ushort class2Count, params short[] matrixValues)
        {
            var bytes = new List<byte>();
            void Write(ushort v) { bytes.Add((byte)(v >> 8)); bytes.Add((byte)v); }

            Write(2);              // PosFormat
            Write(0);              // Coverage offset
            Write(valueFormat1);
            Write(valueFormat2);
            Write(0);              // ClassDef1 offset
            Write(0);              // ClassDef2 offset
            Write(class1Count);
            Write(class2Count);
            foreach (var v in matrixValues) Write((ushort)v);

            return bytes.ToArray();
        }

        private static PairPosSubTableFormat2 Deserialize(byte[] bytes)
        {
            using var reader = new FontsBinaryReader(new MemoryStream(bytes));
            return new PairPosSubTableFormat2Deserializer(reader).Deserialize(0);
        }

        [TestMethod]
        public void Deserialize_EmptyValueFormatsWithHugeClassCounts_ReturnsNull()
        {
            var bytes = BuildSubtable(0, 0, 65535, 65535);

            Assert.AreEqual(16, bytes.Length);
            Assert.IsNull(Deserialize(bytes));
        }

        [TestMethod]
        public void Deserialize_ClassCountsExceedingAvailableData_ReturnsNull()
        {
            var bytes = BuildSubtable(ValueFormatXAdvance, 0, 65535, 65535);

            Assert.IsNull(Deserialize(bytes));
        }

        [TestMethod]
        public void Deserialize_ValidSmallMatrix_ReadsValues()
        {
            var bytes = BuildSubtable(ValueFormatXAdvance, 0, 2, 2, 10, 20, 30, 40);

            var table = Deserialize(bytes);

            Assert.IsNotNull(table);
            Assert.AreEqual((ushort)2, table.Class1Count);
            Assert.AreEqual((ushort)2, table.Class2Count);
            Assert.AreEqual((short)10, table.ClassMatrix[0, 0].Value1.XAdvance);
            Assert.AreEqual((short)20, table.ClassMatrix[0, 1].Value1.XAdvance);
            Assert.AreEqual((short)30, table.ClassMatrix[1, 0].Value1.XAdvance);
            Assert.AreEqual((short)40, table.ClassMatrix[1, 1].Value1.XAdvance);
        }

        [TestMethod]
        public void Deserialize_EqualCells_ShareOneRecord()
        {
            var bytes = BuildSubtable(ValueFormatXAdvance, 0, 2, 3,
                0, -50, 0,
                -50, 0, 10);

            var table = Deserialize(bytes);
            var m = table.ClassMatrix;

            Assert.AreSame(m[0, 0], m[0, 2]);
            Assert.AreSame(m[0, 0], m[1, 1]);
            Assert.AreSame(m[0, 1], m[1, 0]);
            Assert.AreNotSame(m[0, 0], m[0, 1]);
            Assert.AreNotSame(m[0, 0], m[1, 2]);

            Assert.AreEqual((short)0, m[0, 0].Value1.XAdvance);
            Assert.AreEqual((short)-50, m[0, 1].Value1.XAdvance);
            Assert.AreEqual((short)10, m[1, 2].Value1.XAdvance);
        }

        [TestMethod]
        public void Deserialize_CellsDifferingOnlyInOneField_AreNotShared()
        {
            // All eight fields in Value1 and XAdvance in Value2. Each cell differs from the first
            // in exactly one field, so no two cells may share a record.
            const ushort AllFields = 0x00FF;
            var cells = new List<short>();
            short[] baseCell = { 1, 2, 3, 4, 5, 6, 7, 8, 9 };
            cells.AddRange(baseCell);
            for (int field = 0; field < baseCell.Length; field++)
            {
                var cell = (short[])baseCell.Clone();
                cell[field] += 100;
                cells.AddRange(cell);
            }

            var bytes = BuildSubtable(AllFields, ValueFormatXAdvance, 1, (ushort)(baseCell.Length + 1), cells.ToArray());
            var table = Deserialize(bytes);

            for (int a = 0; a < table.Class2Count; a++)
                for (int b = a + 1; b < table.Class2Count; b++)
                    Assert.AreNotSame(table.ClassMatrix[0, a], table.ClassMatrix[0, b], "Cells " + a + " and " + b);

            var first = table.ClassMatrix[0, 0];
            Assert.AreEqual((short)1, first.Value1.XPlacement);
            Assert.AreEqual((short)2, first.Value1.YPlacement);
            Assert.AreEqual((short)3, first.Value1.XAdvance);
            Assert.AreEqual((short)4, first.Value1.YAdvance);
            Assert.AreEqual((ushort)5, first.Value1.XPlacementDeviceOffset);
            Assert.AreEqual((ushort)6, first.Value1.YPlacementDeviceOffset);
            Assert.AreEqual((ushort)7, first.Value1.XAdvanceDeviceOffset);
            Assert.AreEqual((ushort)8, first.Value1.YAdvanceDeviceOffset);
            Assert.AreEqual((short)9, first.Value2.XAdvance);
            Assert.AreEqual((ushort)106, table.ClassMatrix[0, 6].Value1.YPlacementDeviceOffset);
            Assert.AreEqual((short)109, table.ClassMatrix[0, 9].Value2.XAdvance);
        }
    }
}
