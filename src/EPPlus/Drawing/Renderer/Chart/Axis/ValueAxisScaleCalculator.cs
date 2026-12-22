using EPPlus.Fonts.OpenType.Tables.Cmap;
using Microsoft.VisualBasic;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Interfaces.Fonts;
using OfficeOpenXml.Style;
using OfficeOpenXml.Style.XmlAccess;
using OfficeOpenXml.Utils.String;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using System;
using System.Collections.Generic;

internal class ValueAxisScaleCalculator
{
    /// <summary>
    /// The automatic major unit is never smaller than the padded range (before rounding to the unit) divided by this, however long the axis is.
    /// Rounding the min and max outward to the unit adds up to two intervals, so the axis can show up to 12 intervals (13 labels).
    /// Calibrated against Excel: a padded range of 4874 gives 500 (so not 9), and 1050 gives 200 (so not 11).
    /// </summary>
    private const int MaxUnitsInPaddedRange = 10;
    /// <summary>
    /// Space along a horizontal axis each label needs, as a factor of its width, when that is more than <see cref="MinHorizontalLabelSpacing"/>.
    /// Calibrated against Excel with the AxisUnitCalibration workbook (64 bar charts, Calibri 10pt, labels 1 to 9 characters,
    /// plot areas 185 - 653 px): the samples allow 1.130 - 1.140.
    /// </summary>
    private const double LabelSpacingFactor = 1.135;
    /// <summary>
    /// Minimum space between the labels of a horizontal value axis, in points. Short labels (up to about 7 digits at 10pt) all switch unit
    /// at the same plot widths, so the space they need does not depend on their width.
    /// Calibrated with the AxisUnitCalibration workbook: the samples allow 35.6 - 39.2pt. Only 10pt labels were sampled.
    /// </summary>
    private const double MinHorizontalLabelSpacing = 37.5;
    /// <summary>
    /// Minimum space between the labels of a vertical value axis, in points. It does not grow with the font size, only the line height must fit.
    /// Calibrated against Excel with the ValueAxisScale workbook: 24 charts with 9pt labels allow 13.65 - 15.34pt,
    /// and 18pt labels accept 24.1pt (so 1.33 times the line height, 29pt, is too much).
    /// </summary>
    internal const double MinVerticalLabelSpacing = 14.5;

    /// <param name="dataMin">The data minimum.</param>
    /// <param name="dataMax">The data maximum.</param>
    /// <param name="chartHeightPixels">Only used when the labels can't be measured.</param>
    /// <param name="axisOptions">The axis options. ChartSize is the plot area.</param>
    /// <param name="shaper">The shaper for the axis label font, used to measure the labels.</param>
    /// <param name="fontSize">The axis label font size.</param>
    internal static AxisScale Calculate(double dataMin, double dataMax, double chartHeightPixels, AxisOptions axisOptions = null, ITextShaper shaper = null, float fontSize = 0)
    {
        if (axisOptions.Axis.LogBase > 1)
        {
            return GetLogScale(ref dataMin, ref dataMax, chartHeightPixels, ref axisOptions);
        }
        else
        {
            return GetNumberScale(ref dataMin, ref dataMax, chartHeightPixels, ref axisOptions, shaper, fontSize);
        }
    }

    private static AxisScale GetNumberScale(ref double dataMin, ref double dataMax, double chartHeightPixels, ref AxisOptions axisOptions, ITextShaper shaper, float fontSize)
    {
        if (axisOptions == null)
        {
            axisOptions = new AxisOptions();
        }

        var desiredTicks = chartHeightPixels < 200 ? 4 :
                               chartHeightPixels < 400 ? 5 : 6;

        // Handle equal data series.
        if (dataMin == dataMax)
        {
            if (dataMin < 0)
            {
                dataMax = 0;
            }
            else
            {
                dataMin = 0;
            }
        }

        var isAllPositive = dataMin >= 0 && dataMax >= 0;
        var isAllNegative = dataMin <= 0 && dataMax <= 0;
        if (dataMin < 0 && dataMax > 0 && axisOptions.IsStacked100)
        {
            desiredTicks *= 2;
        }

        //Data min/max with any locked value applied.
        var lo = axisOptions.LockedMin ?? dataMin;
        var hi = axisOptions.LockedMax ?? dataMax;

        double axisMin, axisMax;
        if (axisOptions.AddPadding)
        {
            GetPaddedMinMax(lo, hi, isAllPositive, isAllNegative, axisOptions, out axisMin, out axisMax);
        }
        else
        {
            //Unchanged from the previous implementation.
            if (axisOptions.LockedMin.HasValue == false && isAllPositive && hi - lo > 0 && lo / (hi - lo) < 5)
            {
                lo = 0;
            }
            axisMin = lo;
            axisMax = hi;
        }

        //All values are zero (or there are no values): the axis has no range, and every position on it would be NaN.
        //Excel shows 0 to 1 in this case. A locked end is kept and the other end is moved.
        if (axisMax == axisMin)
        {
            if (axisOptions.LockedMax.HasValue == false)
            {
                axisMax = axisMin + 1;
            }
            else if (axisOptions.LockedMin.HasValue == false)
            {
                axisMin = axisMax - 1;
            }
        }

        //The major unit. A locked unit is used as is, but the min and max are still calculated and rounded to it.
        double scaleInterval;
        if (axisOptions.LockedInterval.HasValue && axisOptions.LockedInterval.Value > 0)
        {
            scaleInterval = axisOptions.LockedInterval.Value;
        }
        else
        {
            scaleInterval = GetAutoMajorUnit(axisMin, axisMax, desiredTicks, shaper, fontSize, axisOptions);
        }

        if (axisOptions.AddPadding)
        {
            //Round outwards to the major unit. Zero needs no rounding.
            if (!axisOptions.LockedMin.HasValue && axisMin != 0) axisMin = Math.Floor(axisMin / scaleInterval) * scaleInterval;
            if (!axisOptions.LockedMax.HasValue && axisMax != 0) axisMax = Math.Ceiling(axisMax / scaleInterval) * scaleInterval;
        }
        else
        {
            //Unchanged from the previous implementation.
            if (axisMax != 0 && axisMin / axisMax >= 0.2)
            {
                axisMin = 0;
            }
            else
            {
                axisMin = Math.Floor(axisMin / scaleInterval) * scaleInterval;
            }
        }

        var tickCount = (int)Math.Round((axisMax - axisMin) / scaleInterval) + 1;
        if (tickCount > 12 && axisOptions.LockedInterval.HasValue == false)
        {
            tickCount /= 2;
            scaleInterval *= 2;

            var diff = ((decimal)(axisMax - axisMin)) % (decimal)(scaleInterval); //We use decimal here to avoid floating point issues.
            if (diff != 0 && axisMin != 0 && axisOptions.LockedMin.HasValue == false)
            {
                axisMin = (double)((decimal)axisMin - diff);
            }
        }

        return new AxisScale
        {
            Min = axisOptions.LockedMin ?? axisMin,
            Max = axisOptions.LockedMax ?? axisMax,
            MajorInterval = scaleInterval,
            MinorInterval = scaleInterval / 5,
            TickCount = tickCount,
        };
    }

    /// <summary>
    /// Excel's automatic min and max for a value axis, before they are rounded to the major unit.
    /// The axis includes zero unless all data has the same sign and the data range is less than 1/6 of the value furthest from zero.
    /// In that case the axis extends half the data range beyond the data, on the side towards zero.
    /// The other end is padded by 5% of the distance from the near end of the axis (zero, the adjusted end or the locked value).
    /// </summary>
    /// <param name="lo">The data minimum, or the locked minimum.</param>
    /// <param name="hi">The data maximum, or the locked maximum.</param>
    private static void GetPaddedMinMax(double lo, double hi, bool isAllPositive, bool isAllNegative, AxisOptions axisOptions, out double axisMin, out double axisMax)
    {
        var range = hi - lo;
        if (axisOptions.IsStacked100)
        {
            //Unchanged from the previous implementation.
            axisMin = axisOptions.LockedMin ?? Math.Min(Math.Max(isAllPositive && range > 0 && lo / range < 5 ? 0 : lo, -1), 0);
            axisMax = axisOptions.LockedMax ?? Math.Min(hi + (hi - axisMin) * 0.05, 1);
            if (axisOptions.LockedMax.HasValue == false && axisMax > 0 && isAllNegative) axisMax = 0;
            return;
        }

        var isNarrowPositive = axisOptions.LockedMin.HasValue == false && isAllPositive && lo > 0 && range > 0 && lo / range >= 5;
        var isNarrowNegative = axisOptions.LockedMax.HasValue == false && isAllNegative && hi < 0 && range > 0 && -hi / range >= 5;

        //The end towards zero. NaN means it is padded below.
        double minEnd = double.NaN, maxEnd = double.NaN;
        if (axisOptions.LockedMin.HasValue) minEnd = axisOptions.LockedMin.Value;
        else if (isNarrowPositive) minEnd = Math.Max(0, lo - range / 2);
        else if (isAllPositive) minEnd = 0;

        if (axisOptions.LockedMax.HasValue) maxEnd = axisOptions.LockedMax.Value;
        else if (isNarrowNegative) maxEnd = Math.Min(0, hi + range / 2);   //Mirror of the positive rule, not verified against Excel.
        else if (isAllNegative) maxEnd = 0;

        //Pad the remaining ends by 5% of the distance from the other end of the axis, or from the data if both ends are padded (data on both sides of zero).
        axisMax = double.IsNaN(maxEnd) ? hi + (hi - (double.IsNaN(minEnd) ? lo : minEnd)) * 0.05 : maxEnd;
        axisMin = double.IsNaN(minEnd) ? lo - ((double.IsNaN(maxEnd) ? hi : maxEnd) - lo) * 0.05 : minEnd;

        if (isAllPositive && axisMin < 0) axisMin = 0;
        if (isAllNegative && axisMax > 0) axisMax = 0;
    }

    /// <summary>
    /// Excel's automatic major unit: the smallest 1, 2 or 5 times a power of ten that fits the padded range into at most <see cref="MaxUnitsInPaddedRange"/> units,
    /// and that leaves each label enough space along the axis.
    /// On a vertical axis each label needs <see cref="MinVerticalLabelSpacing"/> or its line height.
    /// On a horizontal axis each label needs <see cref="MinHorizontalLabelSpacing"/> or <see cref="LabelSpacingFactor"/> times its width,
    /// and the first and last labels may reach half a label width outside the plot area, so the units must fit in the plot length plus one label width.
    /// </summary>
    /// <param name="axisMin">The automatic min, not yet rounded to the unit.</param>
    /// <param name="axisMax">The automatic max, not yet rounded to the unit.</param>
    /// <param name="desiredTicks">The previous heuristic, used when the labels or the plot area can't be measured.</param>
    private static double GetAutoMajorUnit(double axisMin, double axisMax, int desiredTicks, ITextShaper shaper, float fontSize, AxisOptions axisOptions)
    {
        var range = axisMax - axisMin;
        if (range <= 0) range = Math.Abs(axisMax) > 0 ? Math.Abs(axisMax) : 1;

        var isVertical = axisOptions.Axis?.IsVertical ?? true;
        var plotLength = axisOptions.ChartSize == null ? 0D : (isVertical ? axisOptions.ChartSize.Height : axisOptions.ChartSize.Width);
        if (plotLength > 0) plotLength += axisOptions.ExtraLength;
        if (shaper == null || fontSize <= 0 || plotLength <= 0)
        {
            return GetScaleNumber(range / desiredTicks, true);
        }

        var lineHeight = shaper.GetLineHeightInPoints(fontSize);
        //Start at the finest unit the interval cap allows and coarsen until the labels fit.
        //On a horizontal axis the label width depends on the unit, so it is measured for each candidate.
        var unit = RoundUpToScaleNumber(range / MaxUnitsInPaddedRange);
        for (int i = 0; i < 30; i++)
        {
            double spacing, available;
            if (isVertical)
            {
                spacing = Math.Max(MinVerticalLabelSpacing, lineHeight);
                available = plotLength;
            }
            else
            {
                var widest = Math.Max(GetWidestLabel(axisMin, axisMax, unit, shaper, fontSize, axisOptions), 1D);
                spacing = Math.Max(MinHorizontalLabelSpacing, LabelSpacingFactor * widest);
                available = plotLength + widest;
            }
            var labelsThatFit = Math.Max(1D, Math.Floor(available / spacing));
            if (range / unit <= labelsThatFit + 1e-9)
            {
                break;
            }
            unit = NextScaleNumber(unit);
        }
        return unit;
    }

    /// <summary>
    /// The width of the widest label shown with the given unit, formatted as General.
    /// Excel ignores the axis number format when it picks the unit: a date, accounting or other longer format gives the same unit as General, even if the labels overlap.
    /// </summary>
    private static double GetWidestLabel(double axisMin, double axisMax, double unit, ITextShaper shaper, float fontSize, AxisOptions axisOptions)
    {
        var nf = new ExcelFormatTranslator(ExcelNumberFormat.GetFromBuildInFromID(0), 0);
        double displayUnit = axisOptions.Axis?.DisplayUnit ?? 0D;
        var first = axisMin == 0 ? 0 : Math.Floor(axisMin / unit) * unit;
        var last = axisMax == 0 ? 0 : Math.Ceiling(axisMax / unit) * unit;
        double widest = 0D;
        for (int i = 0; i <= MaxUnitsInPaddedRange * 10; i++)
        {
            var v = Math.Round(first + i * unit, 10);
            if (v > last + unit * 1e-9) break;
            if (displayUnit > 1) v /= displayUnit;
            var text = ValueToTextHandler.FormatValue(v, false, nf, null, out bool _);
            if (string.IsNullOrEmpty(text)) continue;
            var width = shaper.Shape(text).GetWidthInPoints(fontSize);
            if (width > widest) widest = width;
        }
        return widest;
    }

    /// <summary>
    /// The smallest 1, 2 or 5 times a power of ten that is at least <paramref name="value"/>.
    /// </summary>
    private static double RoundUpToScaleNumber(double value)
    {
        var exponent = Math.Floor(Math.Log10(value));
        var power = Math.Pow(10, exponent);
        var fraction = value / power;
        if (fraction <= 1 + 1e-9) return power;
        if (fraction <= 2 + 1e-9) return 2 * power;
        if (fraction <= 5 + 1e-9) return 5 * power;
        return 10 * power;
    }

    /// <summary>
    /// The next 1, 2 or 5 times a power of ten after <paramref name="unit"/>.
    /// </summary>
    private static double NextScaleNumber(double unit)
    {
        var exponent = Math.Floor(Math.Log10(unit) + 1e-9);
        var power = Math.Pow(10, exponent);
        var mantissa = Math.Round(unit / power);
        if (mantissa < 2) return 2 * power;
        if (mantissa < 5) return 5 * power;
        return 10 * power;
    }

    private static double GetScaleNumber(double value, bool round)
    {
        double exponent = Math.Floor(Math.Log10(value));
        double fraction = value / Math.Pow(10, exponent);
        double scaleFraction;

        if (round)
        {
            if (fraction < 1.5) scaleFraction = 1;
            else if (fraction < 3) scaleFraction = 2;
            else if (fraction < 7) scaleFraction = 5;
            else scaleFraction = 10;
        }
        else
        {
            if (fraction <= 1) scaleFraction = 1;
            else if (fraction <= 2) scaleFraction = 2;
            else if (fraction <= 5) scaleFraction = 5;
            else scaleFraction = 10;
        }

        return scaleFraction * Math.Pow(10, exponent);
    }

    public static List<double> GetTickValues(AxisScale scale)
    {
        var ticks = new List<double>();
        for (int i = 0; i < scale.TickCount; i++)
        {
            double tickValue = scale.Min + (i * scale.MajorInterval);
            ticks.Add(Math.Round(tickValue, 10)); // Round to avoid floating point errors
        }
        return ticks;
    }
    private static double FloorLog(double v, double b) => (int)Math.Floor(Math.Log(v) / Math.Log(b));
    private static double CeilLog(double v, double b) => (int)Math.Ceiling(Math.Log(v) / Math.Log(b));

    private static AxisScale GetLogScale(ref double dataMin, ref double dataMax, double chartHeightPixels, ref AxisOptions axisOptions)
    {
        var res = new AxisScale();
        var ax = axisOptions.Axis;
        var b = ax.LogBase.Value;
        //var expMin = FloorLog(dataMin, b);
        var expMax = CeilLog(dataMax, b);
        var unit = axisOptions.LockedInterval ?? b;
        res.Min = axisOptions.LockedMin ?? 1;
        res.Max = axisOptions.LockedMax ?? Math.Pow(unit, expMax);
        if (res.Max <= res.Min) res.Max = res.Min * unit;
        res.MajorInterval = b;

        return res;
    }
}