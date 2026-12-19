using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.Export.ImageRenderer.Svg.Chart;
using EPPlus.Graphics;
using EPPlus.Graphics.Geometry;
using EPPlus.Graphics.TransformPrimitives;
using EPPlusImageRenderer;
using EPPlusImageRenderer.RenderItems;
using EPPlusImageRenderer.Svg;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Net;
using System.Security;

namespace EPPlus.Export.ImageRenderer.RenderItems.SvgItem
{
    internal class ChartSerieDataLabelRenderer : ChartDrawingObjectWithBackground
    {
        //positioning is handled by parent item via these
        private List<SvgDataLabelPoint> dataLabels = new List<SvgDataLabelPoint>();

        private RenderItem seriesIcon = null;
        private int _serieIndex = -1;
        private int _origIndex = -1;
        ExcelDrawingParagraph defaultParagraph;
        BoundingBox plotAreaBounds;
        BoundingBox _defaultMargins;
        ExcelChartDataLabel _dlbl;

        internal double rotation = double.NaN;
        internal Graphics.TranformPoint rotationPoint = null;

        internal override Color? DefaultFillColor { get; }

        internal override Color? DefaultBorderColor => null;

        double? SummedSeries = null;
        int[] _roundedPercents = null;

        GroupRenderItem DatalabelsGroup;

        public ChartSerieDataLabelRenderer(ChartRenderer chart, ExcelChartDataLabel dlbl, BoundingBox maxBounds, ExcelChartStandardSerie serie, List<object> xValues, List<object> yValues, int index) : base(chart)
        {
            DatalabelsGroup = new GroupRenderItem(ChartRenderer.Bounds);
            DatalabelsGroup.Name = "Dlbl_SeriesGroup";

            _serieIndex = index;
            _origIndex = index;
            _dlbl = dlbl;
            plotAreaBounds = chart.Plotarea.Group;

            DefaultFillColor =  dlbl.Fill != null && dlbl.Fill.Color.IsEmpty == false ? dlbl.Fill.Color : Color.Transparent;

            Rectangle.Name = "SerieDataLabel";


            if(yValues != null && yValues.Count != 0)
            {
                SummedSeries = 0d;
                for (var i = 0; i < yValues.Count; i++)
                {
                    SummedSeries += ConvertUtil.GetValueDouble(yValues[i]);
                }

                if (ShowsPercent(serie._chart))
                {
                    _roundedPercents = CalculateRoundedPercentages(yValues);
                }
            }

            if (dlbl.TextBody.Paragraphs.Count != 0)
            {
                defaultParagraph = dlbl.TextBody.Paragraphs[0];
            }

            dlbl.TextBody.GetInsetsInPointsNullable(out double? nullL, out double? nullT, out double? nullR, out double? nullB);

            //Datalabels have different default margins than standard Rectangle shape
            double l = nullL ?? 3.1181102362d;
            double t = nullT ?? 1.4173228346d;
            double r = nullR ?? 3.1181102362d;
            double b = nullB ?? 1.4173228346d;

            _defaultMargins = new BoundingBox(l, t, r, b);

            var dlblSerie = dlbl as ExcelChartSerieDataLabel;
            if (dlblSerie == null || dlblSerie.DataLabels.Count == 0)
            {
                for (int i = 0; i < serie.NumberOfItems; i++)
                {
                    var yVal = yValues == null ? null : yValues[i];
                    var xVal = xValues == null ? (i+1).ToString() : xValues[i];
                    int? roundedPercent = _roundedPercents != null && i < _roundedPercents.Length ? _roundedPercents[i] : (int?)null;
                    if (dlblSerie == null)
                    {
                        AddDatalabel(serie, dlbl, xVal, yValues[i], maxBounds, roundedPercent);
                    }
                    else
                    {
                        AddDatalabel(serie, dlblSerie, xVal, yValues[i], maxBounds, roundedPercent);
                    }
                    //Bit strange but in e.g. pie charts each datapoint counts as a new series for the purposes of legendIcons etc.
                    _serieIndex++;
                }
            }
            else
            {
                int nextIndex = dlblSerie.DataLabels[0].Index;
                var customIndex = 0;
                for (int i = 0; i < serie.NumberOfItems; i++)
                {
                    int? roundedPercent = _roundedPercents != null && i < _roundedPercents.Length ? _roundedPercents[i] : (int?)null;
                    if (i == nextIndex)
                    {
                        var dataLabel = dlblSerie.DataLabels[customIndex++];
                        var individualIndex = dataLabel.Index;
                        var yVal = yValues == null ? null : yValues[i];
                        var xVal = xValues == null ? null : xValues[i];
                        AddDatalabel(serie, dataLabel, xVal, yVal, maxBounds, roundedPercent);

                        if (customIndex < dlblSerie.DataLabels.Count)
                        {
                            nextIndex = dlblSerie.DataLabels[customIndex].Index;
                        }
                    }
                    else
                    {
                        var yVal = yValues == null ? null : yValues[i];
                        var xVal = xValues == null ? null : xValues[i];
                        AddDatalabel(serie, dlblSerie, xVal, yValues[i], maxBounds, roundedPercent);
                    }
                }
            }
        }
        
        private void CreateSeriesIcon(ExcelChartStandardSerie serie, BoundingBox maxBounds, double entryHeight)
        {
            try
            {
                if (ChartRenderer.Legend == null)
                {
                    seriesIcon = LegendIconRenderer.GetSeriesIcon(ChartRenderer, maxBounds, serie, _serieIndex, entryHeight);
                }
                else
                {
                    var legendItem = ChartRenderer.Legend;
                    RenderItem seriesIconOrig;
                    if (_serieIndex >= legendItem.SeriesIcon.Count)
                    {
                        seriesIconOrig = legendItem.SeriesIcon[legendItem.SeriesIcon.Count-1].SeriesIcon;
                    }
                    else
                    {
                        seriesIconOrig = legendItem.SeriesIcon[_serieIndex].SeriesIcon;
                    }

                    var clonedIcon = seriesIconOrig.Clone();

                    if (seriesIconOrig.Style.FillColor == null && seriesIconOrig.Style.GradientFill != null)
                    {
                        clonedIcon.Style.GradientFill = seriesIconOrig.Style.GradientFill;
                    }

                    if (clonedIcon is LineRenderItem lineIcon)
                    {
                        //Start the line at x=0, like the rectangle icons below. The icon group is already positioned,
                        //so the line's legend offset must not be added again.
                        var lineLength = lineIcon.X2 - lineIcon.X1;
                        lineIcon.X1 = 0;
                        lineIcon.X2 = lineLength;
                        lineIcon.Y1 = 0;
                        lineIcon.Y2 = 0;
                    }
                    else if (clonedIcon is RectRenderItem rectIcon)
                    {
                        rectIcon.Left = 0;
                        rectIcon.Top = 0;
                    }


                    seriesIcon = clonedIcon;
                }
            }
            catch(Exception e)
            {
                throw new Exception("Something went wrong in datalabel renderer SeriesIcon", e);
            }
        }

        private RenderItem GetSeriesIcon(ExcelChartStandardSerie serie, BoundingBox maxBounds, double entryHeight)
        {
            //We MUST create a new icon per series. For pie chart each data point is a new series
            //Therefore check if _origIndex matches
            if (seriesIcon == null || _origIndex != _serieIndex)
            {
                CreateSeriesIcon(serie, maxBounds, entryHeight);
                return seriesIcon;
            }
            else
            {
                return seriesIcon.Clone();
            }
        }

        /// <summary>
        /// Excel only shows the percentage in data labels of pie and doughnut charts. Other chart types ignore c:showPercent.
        /// </summary>
        internal static bool ShowsPercent(ExcelChart chartType)
        {
            return chartType != null && chartType.IsTypePieDoughnut();
        }

        /// <summary>
        /// Rounds slice percentages to integers matching Excel's behavior:
        /// round each slice half-away-from-zero first, then adjust by 1 the slices with the
        /// largest rounding error in the needed direction (breaking ties by earliest index).
        /// </summary>
        internal static int[] CalculateRoundedPercentages(IReadOnlyList<object> yValues)
        {
            var count = yValues.Count;
            var result = new int[count];
            if (count == 0)
            {
                return result;
            }

            var values = new double[count];
            double total = 0d;
            for (int i = 0; i < count; i++)
            {
                var v = Math.Abs(ConvertUtil.GetValueDouble(yValues[i]));
                if (!double.IsNaN(v) && !double.IsInfinity(v))
                {
                    values[i] = v;
                    total += v;
                }
            }

            if (total <= 0d)
            {
                return result;
            }

            var errors = new double[count];
            var indices = new int[count];
            int roundedSum = 0;

            for (int i = 0; i < count; i++)
            {
                double exact = values[i] / total * 100d;
                int rounded = (int)Math.Round(exact, 0, MidpointRounding.AwayFromZero);
                result[i] = rounded;
                // Positive error => rounded down; negative error => rounded up.
                errors[i] = exact - rounded;
                indices[i] = i;
                roundedSum += rounded;
            }

            int diff = 100 - roundedSum;
            if (diff > 0)
            {
                Array.Sort(indices, (a, b) =>
                {
                    int cmp = errors[b].CompareTo(errors[a]);
                    return cmp != 0 ? cmp : a.CompareTo(b);
                });

                int toAdjust = Math.Min(diff, count);
                for (int i = 0; i < toAdjust; i++)
                {
                    result[indices[i]]++;
                }
            }
            else if (diff < 0)
            {
                Array.Sort(indices, (a, b) =>
                {
                    int cmp = errors[a].CompareTo(errors[b]);
                    return cmp != 0 ? cmp : a.CompareTo(b);
                });

                int toAdjust = Math.Min(-diff, count);
                for (int i = 0; i < toAdjust; i++)
                {
                    result[indices[i]]--;
                }
            }

            return result;
        }

        /// <summary>
        /// Returns true if the given number format is a percent format with decimal places (e.g. "0.0%", "0.00%").
        /// </summary>
        internal static bool IsDecimalPercentFormat(string format)
        {
            if (string.IsNullOrEmpty(format) || format.Equals("General", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            bool inQuote = false;
            bool inBracket = false;
            bool hasPercent = false;
            bool seenDecimal = false;
            bool hasDecimalDigit = false;

            for (int i = 0; i < format.Length; i++)
            {
                char c = format[i];
                if (inQuote)
                {
                    if (c == '"') inQuote = false;
                    continue;
                }
                if (inBracket)
                {
                    if (c == ']') inBracket = false;
                    continue;
                }
                if (c == '\\')
                {
                    i++;
                    continue;
                }
                if (c == '"')
                {
                    inQuote = true;
                    continue;
                }
                if (c == '[')
                {
                    inBracket = true;
                    continue;
                }
                if (c == ';')
                {
                    break;
                }
                if (c == '%')
                {
                    hasPercent = true;
                }
                else if (c == '.')
                {
                    seenDecimal = true;
                }
                else if (seenDecimal && (c == '0' || c == '#' || c == '?'))
                {
                    hasDecimalDigit = true;
                }
            }

            return hasPercent && hasDecimalDigit;
        }

        private void AddDatalabel(ExcelChartStandardSerie serie, ExcelChartDataLabel dataLabel, object xValue, object yValue, BoundingBox maxBounds, int? roundedPercent = null)
        {
            //We don't add it if it's specified to be deleted
            if (dataLabel.HasDeleteNode == false)
            {
                var newDataLabel = new SvgDataLabelPoint(ChartRenderer, dataLabel, DefaultFillColor);

                var dlblName = $"DatalabelPoint_{dataLabels.Count}";
                newDataLabel.ImportDataLabel(serie, dataLabel, xValue, yValue, defaultParagraph, maxBounds, _defaultMargins, SummedSeries, roundedPercent);
                newDataLabel.DataLabelPointContainer.Name = dlblName;

                if (dataLabel.ShowLegendKey)
                {
                    newDataLabel.AddSeriesIcon(GetSeriesIcon(serie, maxBounds, newDataLabel.Rectangle.Height)); //TODO: Check if Rectangle.Height matches entry height
                }

                dataLabels.Add(newDataLabel);
            }
        }

        internal double GetTextWidth(int index)
        {
            if (dataLabels.Count > index)
            {
                return dataLabels[index].GlobalTextBounds.Width;
            }
            throw new InvalidOperationException("Index larger than collection");
        }

        internal void SetDimensions(int index, Transform basePoint, Transform endPoint, PieSliceTransform maxBoundsPieSlice = null)
        {
            if (dataLabels.Count > index)
            {
                dataLabels[index].SetShapeDimensions(basePoint, endPoint, maxBoundsPieSlice);
            }
        }

        internal void SetParentPoint(BoundingBox parent, int index)
        {
            if (dataLabels.Count > index)
            {
                dataLabels[index].SetParentPoint(parent);
            }
        }

        public override void AppendRenderItems(List<Transform> renderItems)
        {
            DatalabelsGroup.Left = ChartRenderer.Plotarea.Group.Left;
            DatalabelsGroup.Top = ChartRenderer.Plotarea.Group.Top;

            if (double.IsNaN(rotation) == false)
            {
                if (rotationPoint != null)
                {
                    DatalabelsGroup.RotationPoint = rotationPoint;
                }
                DatalabelsGroup.Rotation = rotation;
            }

            if (_dlbl.Fill.IsEmpty == false)
            {
                Rectangle.Style.SetDrawingPropertiesFill(ChartRenderer.Theme, _dlbl.Fill, null);
                DatalabelsGroup.Style.SetDrawingPropertiesFill(ChartRenderer.Theme, _dlbl.Fill, null);
            }

            for (int i = 0; i < dataLabels.Count; i++)
            {
                if (double.IsNaN(rotation) == false)
                {
                    dataLabels[i].CounterRotation = -rotation;
                }

                dataLabels[i].PrepareForRenderAndAddToParent(DatalabelsGroup);
            }

            //With semi-final positions check if any of the BestFit ones overlap
            for (int i = 0; i < dataLabels.Count; i++)
            {
                var currentLabel = dataLabels[i];
                //var currentLabelRect = new Rect(c)

                if(currentLabel.labelPosition == eLabelPosition.BestFit)
                {
                    if(CollisionPass(currentLabel, i))
                    {
                        //If there was a collision attempt to solve at least one more time
                        CollisionPass(currentLabel, i);
                    }
                }
            }

            renderItems.Add(DatalabelsGroup);
        }


        internal bool CollisionPass(SvgDataLabelPoint currentLabel, int i)
        {
            bool adjustedCollision = false;

            for (int j = 0; j < i; j++)
            {
                var bbCurrent = currentLabel.GlobalTextBounds;
                var bbCompare = dataLabels[j].GlobalTextBounds;

                if (Transform.Intersects(bbCurrent, bbCompare))
                {
                    var adjustVector = Transform.GetIntersectAdjustVector(bbCurrent, bbCompare);

                    if ((adjustVector.X == 0 && adjustVector.Y == 0) == false)
                    {
                        currentLabel.DataLabelPointContainer.Left += adjustVector.X;
                        currentLabel.DataLabelPointContainer.Top += adjustVector.Y;
                        adjustedCollision = true;
                    }
                }
            }

            return adjustedCollision;
        }
        internal override Color? GetDefaultFillColor()
        {
            return DefaultFillColor;
        }

        internal override Color? GetDefaultBorderColor()
        {
            return DefaultBorderColor;
        }
    }
}
