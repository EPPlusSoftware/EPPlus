/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/04/2026         EPPlus Software AB           Shared value records when reading GPOS
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.Tables.Gpos.Data.Lookups.LookupType2;
using System;
using System.Collections.Generic;

namespace EPPlus.Fonts.OpenType.Tables.Gpos.Data.Lookups
{
    /// <summary>
    /// Reads value records and returns one shared instance per distinct value, while one subtable
    /// is read. A class kerning matrix has one cell per class pair (often tens of thousands), but
    /// only a few hundred distinct values, and most cells are zero. Without sharing, every cell
    /// cost three objects (about 130 bytes); with sharing it costs one reference.
    /// </summary>
    /// <remarks>
    /// The shared instances are part of a loaded (and possibly cached and shared) font, so they
    /// must not be modified. Nothing in the library modifies a value record after reading it;
    /// subsetting copies references.
    /// </remarks>
    internal sealed class ValueRecordPool
    {
        private readonly Dictionary<ValueKey, ValueRecord> _records = new Dictionary<ValueKey, ValueRecord>();
        private readonly Dictionary<PairKey, PairValueRecord> _pairs = new Dictionary<PairKey, PairValueRecord>();

        /// <summary>Number of distinct value records read so far (for tests and diagnostics).</summary>
        internal int DistinctValueCount => _records.Count;

        /// <summary>
        /// Reads a value record with the given format and returns the shared instance for its value.
        /// </summary>
        internal ValueRecord Read(FontsBinaryReader reader, ushort valueFormat)
        {
            short xPlacement = 0, yPlacement = 0, xAdvance = 0, yAdvance = 0;
            ushort xPlaDevice = 0, yPlaDevice = 0, xAdvDevice = 0, yAdvDevice = 0;

            if ((valueFormat & (ushort)ValueFormatFlags.XPlacement) != 0)
                xPlacement = reader.ReadInt16BigEndian();
            if ((valueFormat & (ushort)ValueFormatFlags.YPlacement) != 0)
                yPlacement = reader.ReadInt16BigEndian();
            if ((valueFormat & (ushort)ValueFormatFlags.XAdvance) != 0)
                xAdvance = reader.ReadInt16BigEndian();
            if ((valueFormat & (ushort)ValueFormatFlags.YAdvance) != 0)
                yAdvance = reader.ReadInt16BigEndian();
            if ((valueFormat & (ushort)ValueFormatFlags.XPlacementDevice) != 0)
                xPlaDevice = reader.ReadUInt16BigEndian();
            if ((valueFormat & (ushort)ValueFormatFlags.YPlacementDevice) != 0)
                yPlaDevice = reader.ReadUInt16BigEndian();
            if ((valueFormat & (ushort)ValueFormatFlags.XAdvanceDevice) != 0)
                xAdvDevice = reader.ReadUInt16BigEndian();
            if ((valueFormat & (ushort)ValueFormatFlags.YAdvanceDevice) != 0)
                yAdvDevice = reader.ReadUInt16BigEndian();

            var key = new ValueKey(
                Pack((ushort)xPlacement, (ushort)yPlacement, (ushort)xAdvance, (ushort)yAdvance),
                Pack(xPlaDevice, yPlaDevice, xAdvDevice, yAdvDevice));

            ValueRecord record;
            if (!_records.TryGetValue(key, out record))
            {
                record = new ValueRecord
                {
                    XPlacement = xPlacement,
                    YPlacement = yPlacement,
                    XAdvance = xAdvance,
                    YAdvance = yAdvance,
                    XPlacementDeviceOffset = xPlaDevice,
                    YPlacementDeviceOffset = yPlaDevice,
                    XAdvanceDeviceOffset = xAdvDevice,
                    YAdvanceDeviceOffset = yAdvDevice
                };
                _records.Add(key, record);
            }
            return record;
        }

        /// <summary>
        /// Returns the shared class-matrix cell for two value records from <see cref="Read"/>.
        /// Only for PairPos format 2, where a cell has no second glyph of its own.
        /// </summary>
        internal PairValueRecord GetPair(ValueRecord value1, ValueRecord value2)
        {
            var key = new PairKey(value1, value2);
            PairValueRecord pair;
            if (!_pairs.TryGetValue(key, out pair))
            {
                pair = new PairValueRecord { Value1 = value1, Value2 = value2 };
                _pairs.Add(key, pair);
            }
            return pair;
        }

        private static ulong Pack(ushort a, ushort b, ushort c, ushort d)
        {
            return ((ulong)a << 48) | ((ulong)b << 32) | ((ulong)c << 16) | d;
        }

        private struct ValueKey : IEquatable<ValueKey>
        {
            private readonly ulong _values;
            private readonly ulong _devices;

            internal ValueKey(ulong values, ulong devices)
            {
                _values = values;
                _devices = devices;
            }

            public bool Equals(ValueKey other)
            {
                return _values == other._values && _devices == other._devices;
            }

            public override bool Equals(object obj)
            {
                return obj is ValueKey && Equals((ValueKey)obj);
            }

            public override int GetHashCode()
            {
                return _values.GetHashCode() * 31 + _devices.GetHashCode();
            }
        }

        /// <summary>Key on the identity of two pooled value records (equal values are the same instance).</summary>
        private struct PairKey : IEquatable<PairKey>
        {
            private readonly ValueRecord _value1;
            private readonly ValueRecord _value2;

            internal PairKey(ValueRecord value1, ValueRecord value2)
            {
                _value1 = value1;
                _value2 = value2;
            }

            public bool Equals(PairKey other)
            {
                return ReferenceEquals(_value1, other._value1) && ReferenceEquals(_value2, other._value2);
            }

            public override bool Equals(object obj)
            {
                return obj is PairKey && Equals((PairKey)obj);
            }

            public override int GetHashCode()
            {
                return System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(_value1) * 31
                       + System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(_value2);
            }
        }
    }
}
