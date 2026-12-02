/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/01/2026         EPPlus Software AB           Tests for MarkToBase subtables without mark classes
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Gpos.Data.Lookups.LookupType4;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Collections.Generic;
using System.IO;

namespace EPPlus.Fonts.OpenType.Tests.Tables.Gpos
{
    /// <summary>
    /// Tests that MarkToBaseSubTableFormat1Deserializer skips a subtable with MarkClassCount 0
    /// (which can never attach a mark) instead of allocating BaseCount empty records, and that
    /// valid subtables are read as before. The subtable bytes are built by hand.
    /// </summary>
    [TestClass]
    public class MarkToBaseSubTableFormat1DeserializerTests
    {
        private static MarkToBaseSubTableFormat1 Deserialize(byte[] bytes)
        {
            using var reader = new FontsBinaryReader(new MemoryStream(bytes));
            return new MarkToBaseSubTableFormat1Deserializer(reader).Deserialize(0);
        }

        private static void Write(List<byte> bytes, ushort v)
        {
            bytes.Add((byte)(v >> 8));
            bytes.Add((byte)v);
        }

        [TestMethod]
        [Timeout(5000)]
        public void Deserialize_ZeroMarkClassCount_ReturnsNull()
        {
            var bytes = new List<byte>();
            Write(bytes, 1);      // PosFormat
            Write(bytes, 0);      // MarkCoverage offset
            Write(bytes, 0);      // BaseCoverage offset
            Write(bytes, 0);      // MarkClassCount
            Write(bytes, 0);      // MarkArray offset
            Write(bytes, 12);     // BaseArray offset
            Write(bytes, 65535);  // BaseArray.BaseCount (no data needed per record when there are no classes)

            Assert.IsNull(Deserialize(bytes.ToArray()));
        }

        [TestMethod]
        [Timeout(5000)]
        public void Deserialize_ValidSubtable_ReadAsBefore()
        {
            var bytes = new List<byte>();
            // Header (0-11)
            Write(bytes, 1);      // PosFormat
            Write(bytes, 12);     // MarkCoverage offset
            Write(bytes, 18);     // BaseCoverage offset
            Write(bytes, 1);      // MarkClassCount
            Write(bytes, 24);     // MarkArray offset
            Write(bytes, 36);     // BaseArray offset
            // Mark coverage, format 1, glyph 10 (12-17)
            Write(bytes, 1); Write(bytes, 1); Write(bytes, 10);
            // Base coverage, format 1, glyph 5 (18-23)
            Write(bytes, 1); Write(bytes, 1); Write(bytes, 5);
            // MarkArray (24-29): one record, class 0, anchor at +6
            Write(bytes, 1); Write(bytes, 0); Write(bytes, 6);
            // Mark anchor, format 1 (30-35)
            Write(bytes, 1); Write(bytes, 100); Write(bytes, 200);
            // BaseArray (36-39): one record with one anchor offset (+4)
            Write(bytes, 1); Write(bytes, 4);
            // Base anchor, format 1 (40-45)
            Write(bytes, 1); Write(bytes, 300); Write(bytes, 400);

            var subtable = Deserialize(bytes.ToArray());

            Assert.IsNotNull(subtable);
            Assert.AreEqual(1, subtable.MarkClassCount);
            CollectionAssert.AreEqual(new ushort[] { 10 }, subtable.MarkCoverage.GetCoveredGlyphs());
            CollectionAssert.AreEqual(new ushort[] { 5 }, subtable.BaseCoverage.GetCoveredGlyphs());
            Assert.AreEqual(1, subtable.MarkArray.MarkCount);
            Assert.AreEqual(0, subtable.MarkArray.Records[0].MarkClass);
            Assert.AreEqual(100, subtable.MarkArray.Records[0].MarkAnchor.XCoordinate);
            Assert.AreEqual(200, subtable.MarkArray.Records[0].MarkAnchor.YCoordinate);
            Assert.AreEqual(1, subtable.BaseArray.BaseCount);
            Assert.AreEqual(300, subtable.BaseArray.Records[0].BaseAnchors[0].XCoordinate);
            Assert.AreEqual(400, subtable.BaseArray.Records[0].BaseAnchors[0].YCoordinate);
        }
    }
}
