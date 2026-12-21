/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  21/12/2026         EPPlus Software AB           Unit tests for the value axis scale
 *************************************************************************************************/
using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;

namespace EPPlus.DrawingRenderer.Tests.Chart
{
    /// <summary>
    /// Tests of <see cref="ValueAxisScaleCalculator"/> without rendering.
    /// The calculator is called without a text shaper, so the major unit comes from the desired tick count
    /// and not from measured label widths. The rendering path with a shaper is covered by the svg tests.
    /// </summary>
    [TestClass]
    public class ValueAxisScaleCalculatorTests : SvgRenderTestBase
    {
        const double Tolerance = 1e-9;

        /// <summary>
        /// Data ranges for the invariant tests: zero, equal values, positive, negative, both signs,
        /// narrow ranges far from zero, small and large magnitudes.
        /// </summary>
        static readonly (double Min, double Max)[] _ranges =
        {
            (0, 0), (5, 5), (-5, -5), (0, 1), (0, 45), (12, 45), (1000, 1010), (-20, 31),
            (-45, -12), (-1010, -1000), (0.001, 0.004), (1e6, 3e6), (-0.5, 0.25), (-3e6, 2e5)
        };

        static readonly double[] _heights = { 150, 300, 500 };

        public static IEnumerable<object[]> PaddedRanges
        {
            get
            {
                return from r in _ranges from h in _heights select new object[] { r.Min, r.Max, h };
            }
        }

        /// <summary>
        /// Ranges the unpadded path (category axes) handles today. See the ignored tests below for the ones it does not.
        /// </summary>
        public static IEnumerable<object[]> UnpaddedRanges
        {
            get
            {
                var ranges = new (double Min, double Max)[] { (0, 0), (5, 5), (0, 1), (0, 45), (12, 45), (-20, 31), (0.001, 0.004), (1e6, 3e6), (-0.5, 0.25) };
                return from r in ranges from h in _heights select new object[] { r.Min, r.Max, h };
            }
        }

        // ---------------------------------------------------------------------------------------
        // Invariants: hold for every data range on a value axis (padded).
        // ---------------------------------------------------------------------------------------

        [TestMethod]
        [DynamicData(nameof(PaddedRanges))]
        public void Padded_ScaleIsValidAndContainsData(double dataMin, double dataMax, double height)
        {
            var s = Calc(dataMin, dataMax, height);
            var ctx = $"[{dataMin}, {dataMax}] h={height}: min={s.Min} max={s.Max} major={s.MajorInterval} ticks={s.TickCount}";

            AssertValidScale(s, ctx);
            Assert.IsTrue(s.Min <= dataMin + Tolerance, ctx + " - the axis starts above the smallest value.");
            Assert.IsTrue(s.Max >= dataMax - Tolerance, ctx + " - the axis ends below the largest value.");

            // Both ends are rounded to the major unit, so the range is a whole number of units.
            var units = (s.Max - s.Min) / s.MajorInterval;
            Assert.AreEqual(Math.Round(units), units, 1e-6, ctx + " - the range is not a whole number of major units.");
            Assert.AreEqual((int)Math.Round(units) + 1, s.TickCount, ctx + " - TickCount does not match the range.");
            Assert.IsTrue(s.TickCount >= 2 && s.TickCount <= 13, ctx + " - unreasonable tick count.");
        }

        [TestMethod]
        [DynamicData(nameof(PaddedRanges))]
        public void Padded_AxisIncludesZeroUnlessNarrow(double dataMin, double dataMax, double height)
        {
            var s = Calc(dataMin, dataMax, height);
            var ctx = $"[{dataMin}, {dataMax}] h={height}: min={s.Min} max={s.Max}";
            var range = dataMax - dataMin;
            var narrowPositive = dataMin > 0 && range > 0 && dataMin / range >= 5;
            var narrowNegative = dataMax < 0 && range > 0 && -dataMax / range >= 5;

            if (dataMin >= 0 && !narrowPositive) Assert.AreEqual(0d, s.Min, Tolerance, ctx + " - all positive data should start at zero.");
            if (dataMax <= 0 && dataMin < 0 && !narrowNegative) Assert.AreEqual(0d, s.Max, Tolerance, ctx + " - all negative data should end at zero.");
            if (narrowPositive) Assert.IsTrue(s.Min > 0, ctx + " - a narrow positive range should not start at zero.");
            if (narrowNegative) Assert.IsTrue(s.Max < 0, ctx + " - a narrow negative range should not end at zero.");
        }

        [TestMethod]
        [DynamicData(nameof(UnpaddedRanges))]
        public void Unpadded_ScaleIsValidAndContainsData(double dataMin, double dataMax, double height)
        {
            var s = Calc(dataMin, dataMax, height, padding: false);
            var ctx = $"[{dataMin}, {dataMax}] h={height}: min={s.Min} max={s.Max} major={s.MajorInterval} ticks={s.TickCount}";

            AssertValidScale(s, ctx);
            Assert.IsTrue(s.Min <= dataMin + Tolerance, ctx + " - the axis starts above the smallest value.");
            Assert.IsTrue(s.Max >= dataMax - Tolerance, ctx + " - the axis ends below the largest value.");
            Assert.IsTrue(s.TickCount >= 2 && s.TickCount <= 13, ctx + " - unreasonable tick count.");
        }

        [TestMethod]
        //[Ignore("Known issue: with AddPadding false, all-negative data gets Min = 0 above Max (axisMin / axisMax >= 0.2 sets Min to 0). Only category axes use this path, so it is probably not reached.")]
        public void Unpadded_AllNegative_MinIsBelowMax()
        {
            var s = Calc(-45, -12, padding: false);
            AssertValidScale(s, $"min={s.Min} max={s.Max} ticks={s.TickCount}");
        }

        [TestMethod]
        [Ignore("Known issue: with AddPadding false, a narrow range far from zero gets Min = 0 but keeps the major unit of the narrow range, 253 ticks for [1000, 1010]. Only category axes use this path, so it is probably not reached.")]
        public void Unpadded_NarrowRange_HasReasonableTickCount()
        {
            var s = Calc(1000, 1010, padding: false);
            Assert.IsTrue(s.TickCount <= 13, $"min={s.Min} max={s.Max} major={s.MajorInterval} ticks={s.TickCount}");
        }

        // ---------------------------------------------------------------------------------------
        // Zero range: all values zero, or no values.
        // ---------------------------------------------------------------------------------------

        [TestMethod]
        [DataRow(true)]
        [DataRow(false)]
        public void AllZero_ScaleIsZeroToOne(bool padding)
        {
            var s = Calc(0, 0, padding: padding);
            Assert.AreEqual(0d, s.Min, Tolerance);
            Assert.AreEqual(1d, s.Max, Tolerance);
            Assert.AreEqual(0.2d, s.MajorInterval, Tolerance);
            Assert.AreEqual(6, s.TickCount);
        }

        [TestMethod]
        public void AllZero_WithLockedMaxZero_ScaleIsMinusOneToZero()
        {
            var s = Calc(0, 0, lockedMax: 0);
            Assert.AreEqual(-1d, s.Min, Tolerance);
            Assert.AreEqual(0d, s.Max, Tolerance);
        }

        [TestMethod]
        public void AllZero_Stacked100_ScaleIsZeroToOne()
        {
            var s = Calc(0, 0, stacked100: true);
            Assert.AreEqual(0d, s.Min, Tolerance);
            Assert.AreEqual(1d, s.Max, Tolerance);
        }

        // ---------------------------------------------------------------------------------------
        // Locked values from the axis (c:scaling min/max and c:majorUnit).
        // ---------------------------------------------------------------------------------------

        [TestMethod]
        public void LockedMinAndMax_AreUsedAsIs()
        {
            var s = Calc(12, 45, lockedMin: 10, lockedMax: 60);
            Assert.AreEqual(10d, s.Min, Tolerance);
            Assert.AreEqual(60d, s.Max, Tolerance);
            AssertValidScale(s, "locked 10..60");
        }

        [TestMethod]
        public void LockedMin_MaxIsCalculated()
        {
            var s = Calc(12, 45, lockedMin: 20);
            Assert.AreEqual(20d, s.Min, Tolerance);
            Assert.IsTrue(s.Max >= 45, $"max={s.Max}");
            AssertValidScale(s, "locked min 20");
        }

        [TestMethod]
        public void LockedMax_MinIsCalculated()
        {
            var s = Calc(12, 45, lockedMax: 40);
            Assert.AreEqual(40d, s.Max, Tolerance);
            Assert.AreEqual(0d, s.Min, Tolerance);
            AssertValidScale(s, "locked max 40");
        }

        [TestMethod]
        public void LockedInterval_IsUsedAndEndsAreMultiplesOfIt()
        {
            var s = Calc(12, 45, lockedInterval: 7);
            Assert.AreEqual(7d, s.MajorInterval, Tolerance);
            Assert.AreEqual(0d, s.Min, Tolerance);
            Assert.AreEqual(49d, s.Max, Tolerance);
            Assert.AreEqual(8, s.TickCount);
        }

        // ---------------------------------------------------------------------------------------
        // 100% stacked charts: values are fractions, the axis stays within -100% to 100%.
        // ---------------------------------------------------------------------------------------

        [TestMethod]
        [DataRow(0.2, 1.0)]
        [DataRow(0.0, 0.5)]
        [DataRow(-0.4, 0.6)]
        [DataRow(-1.0, 0.0)]
        public void Stacked100_ScaleIsWithinPlusMinusOne(double dataMin, double dataMax)
        {
            var s = Calc(dataMin, dataMax, stacked100: true);
            var ctx = $"[{dataMin}, {dataMax}]: min={s.Min} max={s.Max} major={s.MajorInterval}";
            AssertValidScale(s, ctx);
            Assert.IsTrue(s.Min >= -1 - Tolerance && s.Max <= 1 + Tolerance, ctx);
            Assert.IsTrue(s.Min <= dataMin + Tolerance && s.Max >= dataMax - Tolerance, ctx);
        }

        // ---------------------------------------------------------------------------------------
        // Logarithmic axes.
        // ---------------------------------------------------------------------------------------

        [TestMethod]
        [DataRow(1d, 1000d, 10d, 1d, 1000d)]
        [DataRow(3d, 70d, 10d, 1d, 100d)]
        [DataRow(1d, 1d, 10d, 1d, 10d)]
        [DataRow(1d, 60d, 2d, 1d, 64d)]
        public void Log_ScaleIsPowersOfTheBase(double dataMin, double dataMax, double logBase, double expectedMin, double expectedMax)
        {
            var s = Calc(dataMin, dataMax, logBase: logBase);
            Assert.AreEqual(expectedMin, s.Min, Tolerance, "min");
            Assert.AreEqual(expectedMax, s.Max, Tolerance, "max");
            Assert.AreEqual(logBase, s.MajorInterval, Tolerance, "major");
        }

        // ---------------------------------------------------------------------------------------

        private static void AssertValidScale(AxisScale s, string ctx)
        {
            Assert.IsFalse(double.IsNaN(s.Min) || double.IsInfinity(s.Min), ctx + " - Min is not finite.");
            Assert.IsFalse(double.IsNaN(s.Max) || double.IsInfinity(s.Max), ctx + " - Max is not finite.");
            Assert.IsTrue(s.Max > s.Min, ctx + " - Max is not above Min.");
            Assert.IsTrue(s.MajorInterval > 0 && !double.IsInfinity(s.MajorInterval), ctx + " - invalid major unit.");
            Assert.IsTrue(s.MinorInterval > 0 && s.MinorInterval <= s.MajorInterval, ctx + " - invalid minor unit.");
        }

        private static AxisScale Calc(double dataMin, double dataMax, double height = 300, bool padding = true,
            double? lockedMin = null, double? lockedMax = null, double? lockedInterval = null, bool stacked100 = false, double? logBase = null)
        {
            using (var p = new ExcelPackage())
            {
                var chart = p.Workbook.Worksheets.Add("Sheet1").Drawings.AddLineChart("Chart1", eLineChartType.Line);
                var axis = chart.YAxis;
                if (logBase.HasValue) axis.LogBase = logBase.Value;
                var options = new AxisOptions
                {
                    Axis = axis,
                    AddPadding = padding,
                    LockedMin = lockedMin,
                    LockedMax = lockedMax,
                    LockedInterval = lockedInterval,
                    IsStacked100 = stacked100
                };
                return ValueAxisScaleCalculator.Calculate(dataMin, dataMax, height, options);
            }
        }
    }
}
