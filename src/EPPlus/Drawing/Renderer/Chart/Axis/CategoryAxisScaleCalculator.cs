using EPPlus.Export.Renderer;
using EPPlusImageRenderer.Svg;
using OfficeOpenXml;
using OfficeOpenXml.DataValidation;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Information;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Interfaces.Fonts;
using OfficeOpenXml.Utils.DateUtils;
using OfficeOpenXml.Utils.String;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;

namespace EPPlus.Export.ImageRenderer.Svg.Chart.Util
{
    internal class CategoryAxisScaleCalculator
    {

        internal static AxisScale CalculateHorizontalAxisByWidth(ref List<object> values, ITextShaper shaper, float fontSize, AxisOptions options)
        {
            var plotAreaWidth = options.ChartSize.Width;
            var uniqueValues = GetUniqueValues(values, options.IsMulti);

            double widestEntry = fontSize;

            List<object> displayValues;
            if (options.IsMulti)
            {
                displayValues = uniqueValues.ToList();
            }
            else
            {
                displayValues = uniqueValues.Select(x => (object)x.ToString()).ToList();
            }
            //Measure the labels as they are shown; displayValues is still what is returned.
            var labelTexts = options.IsMulti ? displayValues : uniqueValues.Select(x => (object)GetLabelText(x, options)).ToList();
            if (options.IsMulti == false)
            {
                foreach (var value in labelTexts)
                {
                    var entryWidth = shaper.ExtractCharWidths((string)value, fontSize, new ShapingOptions()).Sum();
                    if (entryWidth > widestEntry)
                    {
                        widestEntry = entryWidth;
                    }
                }
            }

            var uniqueItems = displayValues.Count;

            var textHeight = GetTextHeight(shaper, displayValues[0].ToString(), fontSize);

            //Get interval for maximum width with vertical text.
            var interval = options.LockedInterval.HasValue
                ? Math.Max(1, (int)options.LockedInterval.Value)
                : GetMinUnitVerticalText(displayValues.Count, textHeight, plotAreaWidth);

            //Plain text needs its em height along the axis; a filled label box shows its full line box (see Excel: vertical at the default size).
            var labelHasFill = options.Axis.Fill != null && options.Axis.Fill.Style != eFillStyle.NoFill;
            var rotatedTextHeight = labelHasFill ? textHeight : fontSize;

            //Get max text width when using diagonal text
            if (options.Axis.TextBody.RotationAdjustedForTextVertical != 0)
            {
                //An explicit rotation is always kept. If the labels don't fit, skip labels instead of changing the angle.
                //±90 stays Custom so the real angle is used: +90 reads top-to-bottom, -90 bottom-to-top.
                var rot = options.Axis.TextBody.RotationAdjustedForTextVertical;
                var footprint = GetRotatedFootprint(rot, widestEntry, rotatedTextHeight);
                var margin = fontSize * 0.2;
                if (options.LockedInterval.HasValue == false)
                {
                    interval = 1;
                    while (CanGrowInterval(interval, plotAreaWidth) &&
                           FitAsVerticalDiagonalText(displayValues.Count, interval, footprint, margin, plotAreaWidth) == false)
                    {
                        interval++;
                    }
                }
                return new AxisScale()
                {
                    MajorInterval = interval,
                    MinorInterval = 1,
                    Min = 1,
                    Max = displayValues.Count,
                    TextOrientation = eTextOrientation.Custom,
                    DisplayValues = displayValues
                };
            }
            else
            {
                //Space along the axis for a label at 45°.
                var diagonalFootprint = rotatedTextHeight * Math.Sqrt(2);
                var margin = fontSize * 0.2;

                eTextOrientation orientation;
                if (FitAsHorizontalText(labelTexts, interval, shaper, fontSize, plotAreaWidth, options.IsMulti))
                {
                    orientation = eTextOrientation.Horizontal;
                }
                else if (options.IsMulti == false && FitAsWrappedHorizontalText(labelTexts, interval, shaper, fontSize, plotAreaWidth))
                {
                    orientation = eTextOrientation.Horizontal;   //The renderer wraps it within the slot.
                }
                else if (options.IsMulti || FitAsVerticalDiagonalText(displayValues.Count, interval, diagonalFootprint, margin, plotAreaWidth))
                {
                    orientation = eTextOrientation.Diagonal;
                }
                else
                {
                    orientation = eTextOrientation.Vertical;
                }

                return new AxisScale()
                {
                    MajorInterval = interval,
                    MinorInterval = 1,
                    Min = 1,
                    Max = uniqueItems,
                    TextOrientation = orientation,
                    DisplayValues = displayValues
                };
            }
        }
        /// <summary>
        /// Space along the axis that one rotated label needs. Short labels need their rotated bounding-box width;
        /// long labels overlap their neighbours' boxes, so only the line height measured along the axis matters.
        /// </summary>
        private static double GetRotatedFootprint(double rotation, double textWidth, double textHeight)
        {
            var rad = rotation * Math.PI / 180D;
            var sin = Math.Abs(Math.Sin(rad));
            var cos = Math.Abs(Math.Cos(rad));
            var bboxWidth = textWidth * cos + textHeight * sin;
            if (sin < 1e-6) return bboxWidth;
            return Math.Min(textHeight / sin, bboxWidth);
        }
        /// <summary>
        /// Space along a vertical axis that the largest label needs when the labels are rotated or stacked.
        /// Returns 0 for horizontal labels, which keep the one-line rule.
        /// </summary>
        /// <param name="labels">The unique category values</param>
        /// <param name="shaper">The shaper for the axis font</param>
        /// <param name="fontSize">The axis font size in points</param>
        /// <param name="rotatedTextHeight">The text height used across the reading direction of a rotated label</param>
        /// <param name="lineHeight">The line height, used per character for stacked labels</param>
        /// <param name="options">The axis options</param>
        private static double GetVerticalAxisFootprint(List<object> labels, ITextShaper shaper, float fontSize, double rotatedTextHeight, double lineHeight, AxisOptions options)
        {
            var tb = options.Axis.TextBody;
            if (tb == null) return 0D;
            var stacked = ChartAxisRenderer.IsStackedLabelText(tb);
            var rot = tb.RotationAdjustedForTextVertical;
            if (stacked == false && Math.Abs(Math.Sin(rot * Math.PI / 180D)) < 1e-6) return 0D;

            var largest = 0D;
            foreach (var v in labels)
            {
                var text = GetLabelText(v, options);
                double footprint;
                if (stacked)
                {
                    footprint = ChartAxisRenderer.GetStackedHeight(text, lineHeight);
                }
                else
                {
                    //Rotating by an extra 90° swaps sin and cos, giving the footprint along the vertical axis.
                    footprint = GetRotatedFootprint(rot + 90, GetTextWidth(shaper, text, fontSize), rotatedTextHeight);
                }
                if (footprint > largest) largest = footprint;
            }
            return largest;
        }
        internal static AxisScale CalculateVerticalAxisByHeight(ref List<object> values, ITextShaper shaper, float fontSize, AxisOptions options)
        {
            var plotAreaHeight = options.ChartSize.Height;
            List<object> uniqueValues = GetUniqueValues(values, options.IsMulti);
            List<object> displayValues;
            if (options.IsMulti)
            {
                displayValues = uniqueValues.ToList();
            }
            else
            {
                displayValues = uniqueValues.Select(x => (object)x.ToString()).ToList();
            }

            var uniqeItems = displayValues.Count;
            var textHeight = GetTextHeight(shaper, displayValues[0].ToString(), fontSize);
            //Same rule as rotated labels on a horizontal axis: plain text needs its em height per shown label,
            //a filled label box its full line height. Excel keeps every label as long as the slots are at least that high.
            var labelHasFill = options.Axis.Fill != null && options.Axis.Fill.Style != eFillStyle.NoFill;
            var labelHeight = labelHasFill ? textHeight : fontSize;

            //Rotated or stacked labels need the height of their bounding box, not one line. Like rotated labels on a
            //horizontal axis, Excel keeps the angle and skips labels until the widest one fits (e.g. every second month at 90°).
            var margin = 0D;
            if (options.IsMulti == false)
            {
                var footprint = GetVerticalAxisFootprint(uniqueValues, shaper, fontSize, labelHeight, textHeight, options);
                if (footprint > labelHeight)
                {
                    labelHeight = footprint;
                    margin = fontSize * 0.2;
                }
            }

            //tickLblSkip (LockedInterval) wins; otherwise grow until the labels fit.
            int interval = options.LockedInterval.HasValue ? Math.Max(1, (int)options.LockedInterval.Value) : 1;
            while (options.LockedInterval.HasValue == false && CanGrowInterval(interval, plotAreaHeight) &&
                   FitAsVerticalDiagonalText(displayValues.Count, interval, labelHeight, margin, plotAreaHeight) == false)
            {
                interval++;
            }

            return new AxisScale()
            {
                MajorInterval = interval,
                MinorInterval = 1,
                Min = 1,
                Max = uniqeItems,
                TextOrientation = (options.Axis.TextBody?.RotationAdjustedForTextVertical??0D) ==0 ? eTextOrientation.Horizontal : eTextOrientation.Custom,
                DisplayValues = displayValues
            };
        }


        private static bool FitAsHorizontalText(List<object> displayValues, int interval, ITextShaper shaper, float fontSize, double plotAreaWidth, bool isMultLevel)
        {
            var margin = fontSize * 0.1;
            //Each shown label owns 'interval' category slots.
            var slotWidth = plotAreaWidth * interval / displayValues.Count;

            for (int i = 0; i < displayValues.Count; i += interval)
            {
                string text;
                if (isMultLevel)
                {
                    var arr = (object[])displayValues[i];
                    text = arr[arr.Length - 1]?.ToString();
                }
                else
                {
                    text = displayValues[i]?.ToString();
                }

                if (GetTextWidth(shaper, text, fontSize) + margin > slotWidth)
                {
                    return false;
                }
            }
            return true;
        }
        /// <summary>
        /// The label text as shown: numeric categories (e.g. counted 1..n) are formatted with the axis number format.
        /// </summary>
        private static string GetLabelText(object v, AxisOptions options)
        {
            if (v == null) return "";
            if (v is string s) return s;
            var nf = options.Axis.FormatTranslator;
            return nf == null ? v.ToString() : ValueToTextHandler.FormatValue(v, false, nf, null, out _);
        }

        /// <summary>
        /// Excel wraps horizontal text-category labels after a space or hyphen, as many lines as needed,
        /// as long as every word fits the slot. Only when a word doesn't fit are the labels rotated.
        /// </summary>
        private static bool FitAsWrappedHorizontalText(List<object> labels, int interval, ITextShaper shaper, float fontSize, double plotAreaWidth)
        {
            var slotWidth = plotAreaWidth * interval / labels.Count - fontSize * 0.1;
            for (int i = 0; i < labels.Count; i += interval)
            {
                if (WordsFitWidth(labels[i]?.ToString() ?? "", shaper, fontSize, slotWidth) == false) return false;
            }
            return true;
        }

        /// <summary>
        /// True if every word, split after spaces and hyphens with the break character kept on the word, fits within maxWidth.
        /// </summary>
        private static bool WordsFitWidth(string text, ITextShaper shaper, float fontSize, double maxWidth)
        {
            foreach (var part in System.Text.RegularExpressions.Regex.Split(text, @"(?<=[ \-])"))
            {
                if (part.Length > 0 && GetTextWidth(shaper, part.TrimEnd(), fontSize) > maxWidth) return false;
            }
            return true;
        }
        private static bool FitAsVerticalDiagonalText(int itemCount, int interval, double textWidth, double margin, double plotAreaWidthHeight)
        {
            var items = Math.Truncate(itemCount * 1D / interval);
            return items * textWidth + (items - 1) * margin < plotAreaWidthHeight;
        }

        private static int GetMinUnitVerticalText(int itemCount, double textHeight, double plotAreaWidth)
        {
            var interval = 1;
            var margin = 0D;
            var items = Math.Truncate((double)itemCount / interval);
            while (CanGrowInterval(interval, plotAreaWidth) && items * textHeight + (items - 1) * margin  >= plotAreaWidth)
            {
                interval++;
                items = Math.Truncate((double)itemCount / interval);
            }

            return interval;
        }

        internal static List<object> GetUniqueValues(List<object> values, bool isMulti)
        {
            var ret = new List<object>();
            var hs = new HashSet<string>();
            string[] prevNonEmpty=null;
            foreach (var v in values)
            {
                if (v is object[] array)
                {
                    if(isMulti)                    
                    {
                        if(prevNonEmpty==null) prevNonEmpty = new string[array.Length - 1]; //For empty values, we will use previous non empty value in the key to match up hierarki values.
                        var key = "";
                        var o = new object[array.Length];
                        for (int ix = 0;ix<array.Length;ix++)                        
                        {
                            var s = (object[])array[ix];
                            if(ix < array.Length-1 && string.IsNullOrEmpty(s[0].ToString()))
                            {
                                key += prevNonEmpty[ix].ToString() + s[1].ToString();
                            }
                            else
                            {
                                key += s[0].ToString() + s[1].ToString();
                                if (ix < array.Length - 1) prevNonEmpty[ix] = s[0].ToString();
                            }
                            o[ix] = ((object[])array[ix])[0];
                        }
                        if (hs.Add(key))
                        {
                            ret.Add(o);
                        }
                    }
                    else
                    {
                        var key = array[0].ToString() + array[1].ToString();
                        if (hs.Add(key))
                        {
                            ret.Add(array[0]);
                        }
                    }
                }
                else
                {
                    ret.Add(v);
                }
            }
            return ret;
        }

        /// <summary>
        /// Width of a single line of text in points. An empty text has no width.
        /// </summary>
        private static double GetTextWidth(ITextShaper shaper, string text, float fontSize)
        {
            if (string.IsNullOrEmpty(text))
                return 0D;
            return shaper.Shape(text).GetWidthInPoints(fontSize);
        }

        /// <summary>
        /// Line height in points, matching the height previously returned by ITextMeasurer.
        /// An empty text has no height.
        /// </summary>
        private static double GetTextHeight(ITextShaper shaper, string text, float fontSize)
        {
            if (string.IsNullOrEmpty(text))
                return 0D;
            return shaper.GetLineHeightInPoints(fontSize);
        }
        private const int MaxIntervalSearch = 1000;

        /// <summary>
        /// Stops the interval search when the plot area has no room
        /// </summary>
        private static bool CanGrowInterval(int interval, double plotAreaSize)
        {
            return plotAreaSize > 0 && interval < MaxIntervalSearch;
        }

    }
}