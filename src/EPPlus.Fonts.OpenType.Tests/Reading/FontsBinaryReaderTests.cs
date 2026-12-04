/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/04/2026         EPPlus Software AB           Tests for big-endian reads
 *************************************************************************************************/
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.IO;

namespace EPPlus.Fonts.OpenType.Tests.Reading
{
    /// <summary>
    /// Tests the big-endian number reads of FontsBinaryReader: values, byte counting,
    /// the read budget and the end of the data.
    /// </summary>
    [TestClass]
    public class FontsBinaryReaderTests
    {
        private static FontsBinaryReader Reader(params byte[] bytes)
        {
            return new FontsBinaryReader(new MemoryStream(bytes));
        }

        [TestMethod]
        public void ReadBigEndianValues()
        {
            using var reader = Reader(
                0x12, 0x34,                                     // UInt16
                0xFF, 0xFE,                                     // Int16 -2
                0x80, 0x00,                                     // Int16 -32768
                0xAB, 0xCD, 0xEF,                               // UInt24
                0xFF, 0xFF, 0xFF, 0xFD,                         // Int32 -3
                0xDE, 0xAD, 0xBE, 0xEF,                         // UInt32
                0x80, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, // Int64
                0x00, 0x01, 0xFF, 0xFF);                        // UInt16 array

            Assert.AreEqual((ushort)0x1234, reader.ReadUInt16BigEndian());
            Assert.AreEqual((short)-2, reader.ReadInt16BigEndian());
            Assert.AreEqual(short.MinValue, reader.ReadInt16BigEndian());
            Assert.AreEqual(0xABCDEFu, reader.ReadUInt24BigEndian());
            Assert.AreEqual(-3, reader.ReadInt32BigEndian());
            Assert.AreEqual(0xDEADBEEFu, reader.ReadUInt32BigEndian());
            Assert.AreEqual(long.MinValue + 1, reader.ReadInt64BigEndian());
            CollectionAssert.AreEqual(new ushort[] { 1, 0xFFFF }, reader.ReadUInt16ArrayBigEndian(2));
            Assert.AreEqual(29L, reader.TotalBytesRead);
        }

        [TestMethod]
        public void ReadPastEnd_ThrowsEndOfStream()
        {
            using var reader = Reader(0x01, 0x02, 0x03);

            reader.ReadUInt16BigEndian();
            Assert.ThrowsExactly<EndOfStreamException>(() => reader.ReadUInt16BigEndian());
        }

        [TestMethod]
        public void ReadBudget_AppliesToNumberReads()
        {
            using var reader = Reader(0, 1, 0, 2, 0, 3, 0, 4);

            reader.SetReadBudget(4);
            reader.ReadUInt16BigEndian();
            reader.ReadUInt16BigEndian();
            Assert.ThrowsExactly<FontReadBudgetExceededException>(() => reader.ReadUInt16BigEndian());

            reader.ClearReadBudget();
            Assert.AreEqual((ushort)3, reader.ReadUInt16BigEndian());
        }
    }
}
