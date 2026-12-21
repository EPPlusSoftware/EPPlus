/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  27/11/2025         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using EPPlus.DrawingRenderer;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.Export.ImageRenderer.RenderItems.Shared;
using EPPlus.Export.ImageRenderer.Svg.Chart;
using EPPlus.Export.ImageRenderer.Svg.Chart.Util;
using EPPlus.Export.Renderer;
using EPPlus.Fonts.OpenType.Integration;
using EPPlus.Fonts.OpenType.Integration.DataHolders;
using EPPlus.Fonts.OpenType.TextShaping;
using EPPlus.Fonts.OpenType.Utils;
using EPPlus.Graphics;
using EPPlusImageRenderer.RenderItems;
using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Chart.Style;
using OfficeOpenXml.Drawing.Renderer.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart.Defaults;
using OfficeOpenXml.Drawing.Renderer.RenderItems.Textbox;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.Interfaces.Fonts;
using OfficeOpenXml.Style;
using OfficeOpenXml.Style.XmlAccess;
using OfficeOpenXml.Utils.String;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;

namespace EPPlusImageRenderer.Svg
{
    internal class ChartAxisRenderer : ChartDrawingObjectWithBackground, IDrawingChartAxis
    {
        private const double COS45 = 0.70710678118654757; //Constant for Math.Sin(Math.PI / 4) --45 degrees
        private const int MaxAxisSteps = 1000; //'Sanity check' limit

        internal override System.Drawing.Color? DefaultFillColor { get; }
        int _axisMaxItems=-1;
        internal int AxisMaxItems 
        {
            get
            {
                if (_axisMaxItems<0)
                {
                    var mf = Axis.Font.GetMeasureFont(DefaultFonts2007Style.Axis);
                    var shaper = ChartRenderer.RenderContext.GetMeasurementShaper(new FontFormatBase(mf));
                    if (Axis.IsVertical)
                    {
                        var lineHeight = shaper.GetLineHeightInPoints(mf.Size);
                        _axisMaxItems = (int)(ChartRenderer.Plotarea.Rectangle.Height / lineHeight * 0.8);
                    }
                    else
                    {
                        var lineWidth = mf.Size*5; //Estimate the width of a character in points. This is a rough estimate and may not be accurate for all fonts.
                        _axisMaxItems = (int)(Rectangle.Width / GetTextWidest(Axis, false) * 1.3);
                    }
                    //_axisMaxItems -= _axisMaxItems % 2; //Removed for now
                }
                return _axisMaxItems;
            }
        }
        internal ChartAxisRenderer(ChartRenderer sc, ExcelChartAxisStandard ax) : base(sc)
        {
            Axis = ax;
            SetMargins(ax.TextBody);

            DefaultFillColor = Color.Transparent;

            _values = ax.GetAxisValues(out bool isCount, out bool isNumeric, out bool isDate, out bool isMulti);

            if (IsCatAx() && ChartRenderer.TrendLineForward > 0)
            {
                ChartTypeDrawer.AddTrendlineForwarding(ChartRenderer, _values);
            }
            if (IsCatAx() && isDate && isCount == false && ChartRenderer.TrendLineBackward > 0)
            {
                ChartTypeDrawer.AddTrendlineBackward(ChartRenderer, _values);
            }


            IsCount = isCount;
            IsNumeric = isNumeric;
            //Excel scales a value axis by number, even if it has a date format. The format only affects the labels.
            IsDateAutoAxis = isDate && isCount == false && ax.AxisType != eAxisType.Val;
            _isMulti = isMulti;

            if (sc.Chart.Series.Count == 0)
            {
                return;
            }

            if (ax.HasTitle)
            {
                Title = new ChartTitleRenderer(sc, ax.Title, "Axis Title", this);
            }
            else
            {
                Title = null;
            }

            if (Axis.DisplayUnitTitle.Exists)
            {
                DisplayUnitTitle = new ChartTitleRenderer(ChartRenderer, (ExcelChartTitleStandard)Axis.DisplayUnitTitle,
                    GetUnitDefaultText(), this, true);
            }
        }

        List<object> _values;
        bool _isMulti;

        internal void UpdateValueScale()
        {
            Values = GetAxisValue(Axis, ChartRenderer.Plotarea.Rectangle, out double? min, out double? max, out double? majorUnit, out eTimeUnit? dateUnit, out eTextOrientation orientation);
            
            if (_isMulti)
            {
                LimitMultiLevels();
                AxisValues = null;
                AxisValuesMulti = Values.Select(x => ((object[])x).Select(s=>s.ToString()).ToArray()).ToList();
                if (_multiLevelsTrimmed)
                {
                    //Excel ends the labels of the outermost shown level with an ellipsis when levels are left out.
                    foreach (var s in AxisValuesMulti)
                    {
                        if (s.Length > 0 && string.IsNullOrEmpty(s[0]) == false) s[0] += "\u2026";
                    }
                }
            }
            else
            {
                AxisValues = GetAxisDisplayValues(Axis, Values, min, max, majorUnit, _isMulti);
                AxisValuesMulti = null;
            }

            Min = min ?? 0D;
            Max = max ?? (Values.Count > 0 ? ConvertUtil.GetValueDouble(Values[Values.Count - 1], false, true) : 0D);
            if (IsDateAutoAxis || IsDateScale)
            {
                Min = SnapToBaseUnit(Min);
                Max = SnapToBaseUnit(Max);
            }

            MajorUnit = majorUnit ?? 1;
            LabelInterval = (AutoAxisType == eAxisType.Cat && IsCount == false) ? Math.Max(1, (int)(majorUnit ?? 1)) : 1;
            var tickMarkSkip = GetUsableTickMarkSkip();
            if (IsCatAx() && IsDateAutoAxis == false && IsCount == false)
            {
                //Text axis: tick marks follow tickMarkSkip (Excel default 1), independent of the label interval.
                MajorUnit = tickMarkSkip ?? 1;
            }
            else if (AutoAxisType == eAxisType.Cat && tickMarkSkip.HasValue)
            {
                MajorUnit = tickMarkSkip.Value;
            }

            var minorUnit = GetUsableMinorUnit();
            if (AutoAxisType == eAxisType.Cat && !(IsDateAutoAxis || IsDateScale))
            {
                //On a category axis (c:catAx) MinorUnit reads c:tickMarkSkip, so use the checked skip, not the raw value GetUsableMinorUnit reads.
                var skip = Axis.AxisType == eAxisType.Cat ? tickMarkSkip : minorUnit;
                MinorUnit = (skip ?? MajorUnit) / 2D;
            }
            else if (IsDateAutoAxis || IsDateScale)
            {
                MinorUnit = minorUnit ?? 1;
            }
            else
            {
                MinorUnit = minorUnit ?? GetAutoMinUnit(MajorUnit);
            }
            MajorDateUnit = dateUnit;
            //Decided from the label texts, since eaVert only stacks labels without Latin letters.
            _isStackedLabels = IsStackedLabelText(Axis.TextBody, AxisValues ?? AxisValuesMulti?.SelectMany(x => x));
            //Stacked labels are always laid out vertically. The scale calculators only know about rotation.
            LabelOrientation = IsStackedLabels ? eTextOrientation.Vertical : orientation;

            if (Rectangle == null)
            {
                Rectangle = new RectRenderItem(ChartRenderer.Bounds);
            }

            if (Axis.Deleted == false)
            {
                if (Axis.Layout.HasLayout)
                {
                    Rectangle = GetRectFromManualLayout(ChartRenderer, Axis.Layout);
                }
                else
                {
                    var aav = Axis.ActualAxisPosition;
                    if (Axis.IsVertical)
                    {
                        //Slot heights and the label count depend on the plot area height.
                        Rectangle.Height = ChartRenderer.Plotarea.Rectangle.Height;
                        var widest = _isMulti ? GetTextWidest(Axis, true) : MeasureLabelExtent();
                        Rectangle.Width = widest + (aav == eAxisPosition.Left ? LeftMargin : RightMargin);
                    }
                    else
                    {
                        //Slot widths decide where labels wrap, so measure against the plot area width.
                        Rectangle.Width = ChartRenderer.Plotarea.Rectangle.Width;
                        Rectangle.Height = _isMulti ? GetMultiLevelHeight() : MeasureLabelExtent();
                    }
                }

                Rectangle.Style.FillColor = "none";

                Line = new LineRenderItem(Rectangle);
                Line.Style.SetDrawingPropertiesBorder(base.ChartRenderer.Theme, Axis.Border, ChartRenderer.Chart.StyleManager.Style?.Title.BorderReference.Color, Axis.Border.IsEmpty == true || Axis.Border.Fill.Style != eFillStyle.NoFill, GetDefaultBorderColor, 1);
                if (Line.Style.BorderWidth < 1)
                {
                    Line.Style.BorderWidth = 1;
                }
            }
        }

        /// <summary>
        /// The minor unit set on the axis, or null to use the automatic one.
        /// A unit that is not a positive number, or that would divide the axis into more than
        /// <see cref="MaxAxisSteps"/> parts, can not be drawn and is ignored.
        /// </summary>
        private double? GetUsableMinorUnit()
        {
            if (Axis.MinorUnit is not double unit) return null;
            if (double.IsNaN(unit) || double.IsInfinity(unit) || unit <= 0) return null;
            var range = Max - Min;
            if (range > 0 && range / unit > MaxAxisSteps) return null;
            return unit;
        }

        /// <summary>
        /// The tick mark skip of a category axis (c:tickMarkSkip, set through MinorUnit on a category axis), or null to use the default.
        /// A skip counts categories, so it must be a whole number of at least 1. Anything else can not be drawn and is ignored.
        /// </summary>
        private double? GetUsableTickMarkSkip()
        {
            if (Axis.TickMarksSkipped is not double skip) return null;
            if (double.IsNaN(skip) || double.IsInfinity(skip) || skip < 1) return null;
            return Math.Floor(skip);//Truncated, as the label interval (tickLblSkip) is.
        }

        /// <summary>
        /// The maximum part of the chart height the labels of a horizontal multi-level category axis may use.
        /// Excel shows the 5 innermost of 11 category levels in a 200px high chart, without space between the level rows.
        /// </summary>
        const double MaxMultiLevelHeightFactor = 0.4;
        /// <summary>
        /// If any outer category level groups categories (has empty cells after a label). Without groups Excel draws no group lines
        /// and no space between the level rows.
        /// </summary>
        bool _multiLevelGrouped = true;
        /// <summary>
        /// If outer category levels were left out because they do not fit.
        /// </summary>
        bool _multiLevelsTrimmed = false;
        /// <summary>
        /// Removes the outermost category levels that do not fit, so the labels never take more than
        /// <see cref="MaxMultiLevelHeightFactor"/> of the chart height. The innermost level, closest to the axis, is the last item in each value array.
        /// </summary>
        private void LimitMultiLevels()
        {
            _multiLevelGrouped = true;
            _multiLevelsTrimmed = false;
            if (Axis.IsVertical || Values == null || Values.Count == 0) return;
            var levels = (Values[0] as object[])?.Length ?? 0;
            if (levels <= 1) return;
            _multiLevelGrouped = HasMultiLevelGroups(levels);

            var mf = Axis.Font.GetMeasureFont(DefaultFonts2007Style.Axis);
            var shaper = ChartRenderer.RenderContext.GetMeasurementShaper(new FontFormatBase(mf));
            var lineHeight = shaper.GetLineHeightInPoints(mf.Size);
            if (lineHeight <= 0) return;

            //The rows are laid out as in AddTextboxesMultiHorizontal: the first row is one line high, the other rows add a line and a margin (only with groups).
            var rowStep = lineHeight + (_multiLevelGrouped ? mf.Size * 0.5 : 0D);
            var maxHeight = ChartRenderer.ChartArea.Rectangle.Height * MaxMultiLevelHeightFactor;
            var maxLevels = Math.Max(1, 1 + (int)((maxHeight - lineHeight) / rowStep));
            if (levels <= maxLevels) return;

            var skip = levels - maxLevels;
            Values = Values.Select(x => x is object[] a ? (object)a.Skip(skip).ToArray() : x).ToList();
            _multiLevelsTrimmed = true;
        }
        /// <summary>
        /// Checks if any outer level (all but the innermost, last, level) has an empty cell, meaning a label spans several categories.
        /// </summary>
        /// <summary>
        /// The height of the rows of a horizontal multi-level category axis after the first row, in points. Zero for other axes.
        /// </summary>
        internal double GetMultiLevelExtraLength()
        {
            if (_isMulti == false || Axis.IsVertical || AxisValuesMulti == null || AxisValuesMulti.Count == 0) return 0D;
            var levels = AxisValuesMulti[0].Length;
            if (levels <= 1) return 0D;
            var mf = Axis.Font.GetMeasureFont(DefaultFonts2007Style.Axis);
            var shaper = ChartRenderer.RenderContext.GetMeasurementShaper(new FontFormatBase(mf));
            var lineHeight = shaper.GetLineHeightInPoints(mf.Size);
            var margin = _multiLevelGrouped ? mf.Size * 0.5 : 0D;
            return (levels - 1) * (lineHeight + margin);
        }
        /// <summary>
        /// The height of a horizontal multi-level category axis, as laid out by <see cref="AddTextboxesMultiHorizontal"/>:
        /// the label gap, one line for the first row and a line plus the group margin for each of the other rows.
        /// Rotated labels use <see cref="GetTextHeight"/>.
        /// </summary>
        private double GetMultiLevelHeight()
        {
            if (LabelOrientation != eTextOrientation.Horizontal || AxisValuesMulti == null || AxisValuesMulti.Count == 0)
            {
                return GetTextHeight(Axis, true);
            }
            var levels = AxisValuesMulti.Max(x => x.Length);
            var mf = Axis.Font.GetMeasureFont(DefaultFonts2007Style.Axis);
            var shaper = ChartRenderer.RenderContext.GetMeasurementShaper(new FontFormatBase(mf));
            var lineHeight = shaper.GetLineHeightInPoints(mf.Size);
            var margin = _multiLevelGrouped ? mf.Size * 0.5 : 0D;
            return GetLabelGap() + lineHeight + (levels - 1) * (lineHeight + margin);
        }
        private bool HasMultiLevelGroups(int levels)
        {
            foreach (var v in Values)
            {
                if (v is object[] a)
                {
                    for (int k = 0; k < Math.Min(levels - 1, a.Length); k++)
                    {
                        if (a[k] == null || string.IsNullOrEmpty(a[k].ToString())) return true;
                    }
                }
            }
            return false;
        }

        private string GetUnitDefaultText()
        {
            switch(Axis.DisplayUnit)
            {
                case 0:
                    return "";
                case 100:
                    return "Hundreds";
                case 1000:
                    return "Thousands";
                case 1000000:
                    return "Millions";
                case 1000000000:
                    return "Billions";
                case 1000000000000:
                    return "Trillions";
                default:
                    return $"x {Axis.DisplayUnit}";
            }
        }

        public void CalculateWidthHeightFromContent()
        {
            if (Axis.Deleted == false)
            {
                if (Axis.Layout.HasLayout == false && Textboxes != null && Textboxes.TextBoxes != null && Textboxes.TextBoxes.Count > 0)
                {
                    var aav = Axis.ActualAxisPosition;
                    var widest = GetTextWidest(Axis, _isMulti);

                    var lastTb = Textboxes.TextBoxes.Last();

                    var highest = GetTextHeight(Axis, _isMulti);

                    //Horizontal rotated labels are already sized by MeasureLabelExtent, using the extent from PlaceRotatedLabel.
                    //Here tb.Top/Left are the unrotated box and tb.Width/Height the rotated one, so the sum overshoots.
                    if (Textboxes.TextBoxes.Last().InnerRotation != 0 && _bandBottom <= _bandTop)
                    {
                        var diffW = (lastTb.GlobalLeft + lastTb.Width) - (Rectangle.GlobalLeft +  Rectangle.Width);
                        if (diffW > 0)
                        {
                            Rectangle.Width += diffW;
                        }

                        var diffH = (lastTb.GlobalTop + lastTb.Height) - (Rectangle.GlobalTop + Rectangle.Height);
                        if(diffH > 0)
                        {
                            Rectangle.Height += diffH;
                        }
                    }

                }
                else
                {
                   //DO nothing it's been handled previously
                }
            }
        }


        public eAxisType AutoAxisType
        {
            get
            {
                if(Axis.AxisType == eAxisType.Cat)
                {
                    if(IsDateAutoAxis)
                    {
                        return eAxisType.Date;
                    }
                }
                return Axis.AxisType;
            }
        }
        private double GetAutoMinUnit(double majorUnit)
        {
            if (Axis.LogBase.HasValue)
            {
                return 1;
            }
            else
            {
                return majorUnit / 5;
            }
        }

        internal ExcelChartAxisStandard Axis { get; }
        internal LineRenderItem Line { get; set; }
        private List<string> GetAxisDisplayValues(ExcelChartAxisStandard ax, List<object> values, double? min, double? max, double? majorUnit, bool isMulti)
        {
            var displayValues = new List<string>();
            //A category or date axis without a c:numFmt element shows its labels in the General format, even on a date axis.
            var useGeneral = ax.AxisType != eAxisType.Val && ax.ExistsNode("c:numFmt") == false;
            var nf = useGeneral ? null : ax.FormatTranslator;
            //Excel replaces the format with a default date format if the axis is date based.
            if (nf==null)
            {
                int nfCode;
                if(IsDateAutoAxis && useGeneral == false)
                {
                    nfCode = 14; //14 is standard regional short date.
                }
                else
                {
                    nfCode = 0;
                }
                var sdFormat = ExcelNumberFormat.GetFromBuildInFromID(nfCode); 
                nf = new ExcelFormatTranslator(sdFormat, nfCode);
            }
            if (isMulti)
            {

            }
            else
            {
                foreach (var value in CategoryAxisScaleCalculator.GetUniqueValues(values, isMulti))
                {
                    object v = useGeneral && value is DateTime dt ? dt.ToOADate() : value;
                    string s;
                    if (ax.DisplayUnit > 1)
                    {
                        var d = ConvertUtil.GetValueDouble(v, false, true);
                        d /= ax.DisplayUnit;
                        s = ValueToTextHandler.FormatValue(d, false, nf, null, out bool isValidFormat);
                    }
                    else
                    {
                        s = ValueToTextHandler.FormatValue(v, false, nf, null, out bool isValidFormat);
                    }
                    displayValues.Add(s);
                }
            }
            return displayValues;
        }
        private double GetTextHeight(ExcelChartAxisStandard ax, bool isMulti)
        {            
            //The shaper is obtained through the render context so the family is substituted
            //for the render target, matching the font used in the output.
            var mf = ax.Font.GetMeasureFont(DefaultFonts2007Style.Axis);
            var shaper = ChartRenderer.RenderContext.GetMeasurementShaper(new FontFormatBase(mf));
            var fontSize = mf.Size;
            var lineHeight = shaper.GetLineHeightInPoints(fontSize);

            var highest = 0D;
            if (isMulti)
            {
                foreach (var s in AxisValuesMulti)
                {
                    var height = (s.Length - 1) * lineHeight;
                    switch (LabelOrientation)
                    {
                        case eTextOrientation.Horizontal:
                            height += lineHeight;
                            if (height > highest)
                            {
                                highest = height;
                            }
                            break;
                        case eTextOrientation.Vertical:
                            var lastLevel = s[s.Length - 1] ?? "";
                            var verticalHeight = height + (IsStackedLabels ? GetStackedHeight(lastLevel, lineHeight) : shaper.Shape(lastLevel).GetWidthInPoints(fontSize));
                            if (verticalHeight > highest)
                            {
                                highest = verticalHeight;
                            }
                            break;
                    }
                }
            }
            else
            {
                foreach (var s in AxisValues)
                {
                    //An empty label has no size, as with ITextMeasurer.
                    if (string.IsNullOrEmpty(s))
                        continue;

                    highest = GetHighestAxisValue(shaper, fontSize, lineHeight, highest, s, LabelOrientation);
                }
            }
            return highest.PointToPixel();
        }

        private double GetHighestAxisValue(ITextShaper shaper, float fontSize, float lineHeight, double highest, string s, eTextOrientation labelOrientation)
        {
            switch (labelOrientation)
            {
                case eTextOrientation.Horizontal:
                    if (lineHeight > highest)
                    {
                        highest = lineHeight;
                    }
                    break;
                case eTextOrientation.Custom:
                case eTextOrientation.Diagonal:
                    var diagonalHeight = shaper.Shape(s).GetWidthInPoints(fontSize) * COS45;
                    if (diagonalHeight > highest)
                    {
                        highest = diagonalHeight;
                    }
                    break;
                case eTextOrientation.Vertical:
                    var verticalHeight = IsStackedLabels ? GetStackedHeight(s, lineHeight) : shaper.Shape(s).GetWidthInPoints(fontSize);
                    if (verticalHeight > highest)
                    {
                        highest = verticalHeight;
                    }
                    break;
            }

            return highest;
        }

        private double GetTextWidest(ExcelChartAxisStandard ax, bool isMulti)
        {
            //The shaper is obtained through the render context so the family is substituted
            //for the render target, matching the font the axis labels are measured with.
            var mf = ax.Font.GetMeasureFont(DefaultFonts2007Style.Axis);
            var shaper = ChartRenderer.RenderContext.GetMeasurementShaper(new FontFormatBase(mf));
            var tm = new OpenTypeFontTextMeasurer(shaper);

            var widest = 0f;
            if (isMulti)
            {
                foreach (var s in AxisValuesMulti)
                {
                    var w = tm.MeasureText(s[s.Length - 1], mf);
                    if(w.Width>widest)
                    {
                        widest = w.Width;
                    }
                }
                if (ax.IsVertical)
                {
                    widest += (float)((AxisValuesMulti[0].Length - 1) * shaper.GetLineHeightInPoints(mf.Size) * 1.5);
                }
            }
            else
            {
                foreach (var s in AxisValues)
                {
                    var m = tm.MeasureText(s, mf);
                    if (m.Width > widest)
                    {
                        widest = m.Width;
                    }
                }
            }
            return widest;
        }
        /// <summary>
        /// Builds the label text boxes the same way AddTickmarksAndValues does and returns the space
        /// they need perpendicular to the axis line, in points: the width for vertical axes,
        /// the height for horizontal axes. Single-level labels only.
        /// The boxes are discarded; they are built again with the final rectangle later.
        /// </summary>
        private double MeasureLabelExtent()
        {
            LabelOverflowLeft = 0;
            if (AxisValues == null || AxisValues.Count == 0 || Axis.LabelPosition == eTickLabelPosition.None)
            {
                return 0D;
            }

            var boxes = GetAxisValueTextBoxes(out double widest, out double highest);
            if (boxes.Count == 0) return 0D;

            if (Axis.IsVertical)
            {
                return widest;   //tb.Width is the rotated, wrapped bounding box
            }

            //Rotated labels: tb.Top is the unrotated box, so use the rotated extent tracked by PlaceRotatedLabel.
            if (_bandBottom > _bandTop)
            {
                return LabelsAbove ? Rectangle.Height - _bandTop : _bandBottom;
            }

            var minTop = boxes.Min(tb => tb.Top);
            var maxBottom = boxes.Max(tb => tb.Top + tb.Height);
            //Gap between the axis line and the labels: TopMargin above a top axis (see the anchoring in
            //AddTickmarksAndValues), or the label offset GetAxisItemTop used below a bottom axis.
            var gap = LabelsAbove ? GetLabelGap() : Math.Max(0D, minTop);
            return Math.Max(0D, maxBottom - minTop + gap);
        }
        public List<object> Values
        {
            get;
            private set;
        }
        public List<string> AxisValues { get; private set; }
        public List<string[]> AxisValuesMulti { get; private set; }
        public List<LineRenderItem> MajorTickMarkPositions { get; private set; }
        public List<LineRenderItem> MinorTickMarkPositions { get; private set; }
        public ChartAxisTextBoxes  Textboxes{get; private set;}
        public ChartTitleRenderer Title { get; set; }
        public ChartTitleRenderer DisplayUnitTitle { get; set; }
        public double Min { get; set; }
        public double Max { get; set; }
        public double MajorUnit { get; set; }
        public double MinorUnit { get; set; }
        /// <summary>
        /// Draw every n:th label. tickLblSkip when set, otherwise the interval the scale calculator chose.
        /// Labels are never removed from AxisValues, so each label keeps its own category position.
        /// </summary>
        internal int LabelInterval { get; private set; } = 1;
        /// <summary>
        /// How far rotated labels reach left of the axis start, for the plot area to reserve. Set while measuring.
        /// </summary>
        internal double LabelOverflowLeft { get; private set; }
        /// <summary>
        /// True when diagonal/custom-angle labels are filled as one band behind all labels, as Excel does,
        /// instead of each label box. Set by AddTextboxes.
        /// </summary>
        internal bool FillLabelsAsBand { get; private set; }
        private double _bandLeft, _bandRight, _bandTop, _bandBottom;
        public eTimeUnit? MajorDateUnit { get; set; }
        public eTextOrientation LabelOrientation { get; set; }
        public bool IsDateAutoAxis { get; set; }
        public bool IsNumeric { get; set; }
        public bool IsDateScale
        {
            get;
            private set;
        } = false;
        public bool IsCount { get; set; }

        public override void AppendRenderItems(List<Transform> renderItems)
        {
            var plotareaGroup = ChartRenderer.Plotarea.Group;

            if (Line != null)
            {

                var axisGroup = new GroupRenderItem(ChartRenderer.Plotarea.Rectangle);
                axisGroup.Name = $"Axis_{Axis.Index}";
                axisGroup.Top = plotareaGroup.Top + Line.Y1;
                axisGroup.Left = plotareaGroup.Left + Line.X1;
                if (Axis.IsVertical)
                {
                    Line.X1 = Line.X2 = 0;
                }
                else
                {
                    Line.Y1 = Line.Y2 = 0;
                }

                axisGroup.ChildObjects.Add(Line);
                if (MinorTickMarkPositions != null || MajorTickMarkPositions != null)
                {
                    //The constructor sets the parent, which already adds the group to axisGroup.ChildObjects.
                    //Adding it again rendered every tick mark twice, which made them look heavier than in Excel.
                    var TickMarkGroup = new GroupRenderItem(axisGroup);
                    TickMarkGroup.Name = $"Axis_{Axis.Index}_TickMarkGroup";

                    AddSubGroupingOfRenderItems("MinorTickMarkPositions", MinorTickMarkPositions, TickMarkGroup);
                    AddSubGroupingOfRenderItems("MajorTickMarkPositions", MajorTickMarkPositions, TickMarkGroup);
                }

                //renderItems.Add(axisGroup);
                renderItems.Add(axisGroup);
            }
            DisplayUnitTitle?.AppendRenderItems(renderItems);
            Title?.AppendRenderItems(renderItems);

            //The axis text boxes is rendered later as they have a higher Z-order.
        }


        /// <summary>
        /// Tick mark length in pixels on each side of the axis line, measured from Excel SVG exports.
        /// Major ticks extend about 3.6px (Out, In and Cross), minor ticks about 2.75px.
        /// </summary>
        private const double MajorTickMarkLengthPx = 3.6D;
        private const double MinorTickMarkLengthPx = 2.75D;

        internal void AddTickmarksAndValues(List<RenderItem> DefItems)
        {
            var IsCatAxDataTable = (Axis.ActualAxisPosition == eAxisPosition.Bottom && ChartRenderer.HasDataTable && ChartRenderer.DataTable.IsHeaderBottomAxis); //Do not print axis textboxes if the data table header is the text boxes.
            if (Axis.Deleted == false)
            {
                if((Axis.LogBase ?? 1) > 1)
                {
                    ShrinkList(Values, AxisMaxItems);
                    ShrinkList(AxisValues, AxisMaxItems);
                }

                if (Axis.MajorTickMark != eAxisTickMark.None && !IsCatAxDataTable)
                {
                    MajorTickMarkPositions = AddTickmarks(MajorUnit, MajorDateUnit, double.NaN, MajorTickMarkLengthPx.PixelToPoint(), Axis.MajorTickMark);
                }

                if (Axis.MinorTickMark != eAxisTickMark.None && MinorUnit < MajorUnit && (Axis.LogBase.HasValue==false || Axis.LogBase > 2) && !IsCatAxDataTable)
                {
                    MinorTickMarkPositions = AddTickmarks(MinorUnit, MajorDateUnit, MajorUnit, MinorTickMarkLengthPx.PixelToPoint(), Axis.MinorTickMark);
                }
                else
                {
                    MinorTickMarkPositions = null;
                }
            }

            if(Axis.HasMajorGridlines)
            {
                if(ChartRenderer.Plotarea.MajorGridlinePositions != null && ChartRenderer.Plotarea.MajorGridlinePositions.Count > 0)
                {
                    ChartRenderer.Plotarea.MajorGridlinePositions.AddRange(AddGridlines(MajorUnit, double.NaN, Axis.MajorGridlines, Chart.StyleManager.Style?.GridlineMajor));
                }
                else
                {
                    ChartRenderer.Plotarea.MajorGridlinePositions = AddGridlines(MajorUnit, double.NaN, Axis.MajorGridlines, Chart.StyleManager.Style?.GridlineMajor);
                }
            }

            if ((Axis.HasMinorGridlines))
            {
                ChartRenderer.Plotarea.MinorGridlinePositions = AddGridlines(MinorUnit, MajorUnit, Axis.MinorGridlines, Chart.StyleManager.Style?.GridlineMinor);
            }

            if((AxisValues != null || AxisValuesMulti != null) &&
                (AxisValues?.Count > 0 || AxisValuesMulti?.Count > 0) && 
                Axis.Deleted==false && 
                Axis.LabelPosition != eTickLabelPosition.None &&
                !IsCatAxDataTable) //Do not print axis textboxes if the data table header is the text boxes.
            {
                Textboxes = new ChartAxisTextBoxes(this)
                {
                    AxisName = $"Axis_{Axis.Index}_Textboxes",
                    TextBoxes = GetAxisValueTextBoxes(out double widest, out double highest)
                };

                //Adjust position of the axis textboxes so they adjust to the width or height
                if (AdjustPosBySize)
                {
                    if (Axis.IsVertical)
                    {     
                        if(ChartRenderer.VerticalAxis==this || ChartRenderer.VerticalAxis.Axis.AxisTextboxPosition != Axis.AxisTextboxPosition)
                        {
                            Rectangle.Left -= Rectangle.Width;
                        }
                        else
                        {

                        }
                    }
                    else
                    {
                        if(ChartRenderer.SecondHorizontalAxis == this && Axis.AxisTextboxPosition == eActualAxisPosition.Top)
                        {
                           // Rectangle.Top = Rectangle.Top - Rectangle.Height;
                        }
                        else if (ChartRenderer.HorizontalAxis == this || ChartRenderer.HorizontalAxis.Axis.AxisTextboxPosition != Axis.AxisTextboxPosition)
                        {
                            //Rectangle.Top -= Rectangle.Height;
                        }
                        else if (Axis.AxisTextboxPosition == eActualAxisPosition.Top)
                        {
                            Rectangle.Top = Rectangle.Top - TopMargin;
                        }
                        else
                        {
                            Rectangle.Top = ChartRenderer.HorizontalAxis.Rectangle.Bottom + TopMargin;
                        }
                    }
                }
                
                if (Axis.IsVertical && ChartRenderer.VerticalAxis != this && ChartRenderer.VerticalAxis.Axis.AxisTextboxPosition == Axis.AxisTextboxPosition)
                {
                    if (Axis.AxisTextboxPosition == eActualAxisPosition.Right)
                    {
                        Rectangle.Left = ChartRenderer.VerticalAxis.Rectangle.Right + LeftMargin;
                    }
                    else
                    {
                        Rectangle.Left = ChartRenderer.VerticalAxis.Rectangle.Left - Rectangle.Width - LeftMargin;
                    }
                }
                else if(Axis.IsVertical==false && ChartRenderer.HorizontalAxis != this && ChartRenderer.HorizontalAxis.Axis.AxisTextboxPosition == Axis.AxisTextboxPosition)
                {
                    if (Axis.AxisTextboxPosition == eActualAxisPosition.Bottom)
                    {
                        Rectangle.Top = ChartRenderer.HorizontalAxis.Rectangle.Bottom + TopMargin;
                    }
                    else
                    {
                        Rectangle.Top = ChartRenderer.HorizontalAxis.Rectangle.Top - Rectangle.Height - TopMargin;
                    }
                }

            }
        }
        internal List<RenderItem> MultiCategoryLineRenderItems { get; } = new List<RenderItem>();

        private List<DrawingTextContainer> GetAxisValueTextBoxes(out double widest, out double highest)
        {
            widest = highest = 0;
            if (Axis.LabelPosition == eTickLabelPosition.None) return new List<DrawingTextContainer>();

            //All labels share the axis font. The shaper is obtained through the render context
            //so the family is substituted for the render target, matching the font used in the output.
            var mf = Axis.Font.GetMeasureFont(DefaultFonts2007Style.Axis);
            var shaper = ChartRenderer.RenderContext.GetMeasurementShaper(new FontFormatBase(mf));
            var fontSize = mf.Size;
            var lineHeight = shaper.GetLineHeightInPoints(fontSize);
            var descent = shaper.GetDescentInPoints(fontSize);

            double maxWidth, maxHeight;
            var count = AxisValues == null ? AxisValuesMulti.Count : AxisValues.Count;
            if (Axis.AxisPosition == eAxisPosition.Left || Axis.AxisPosition == eAxisPosition.Right)
            {
                maxWidth = ChartRenderer.ChartArea.Rectangle.Width / 3;          //TODO: Check this value.
                maxHeight = Rectangle.Height / count;
            }
            else
            {
                switch (LabelOrientation)
                {
                    case eTextOrientation.Vertical:
                        maxWidth = ChartRenderer.ChartArea.Rectangle.Height / 3;
                        maxHeight = Rectangle.Width / count;                      //TODO: Check this value.
                        break;
                    case eTextOrientation.Diagonal:
                        maxWidth = ((Rectangle.Width + Rectangle.Height) / COS45) / count;
                        maxHeight = ChartRenderer.ChartArea.Rectangle.Height / 3; //TODO: Check this value.
                        break;
                    case eTextOrientation.Horizontal:
                        maxWidth = Rectangle.Width / count;
                        maxHeight = ChartRenderer.ChartArea.Rectangle.Height / 3; //TODO: Check this value.
                        break;
                    default: //Custom
                        var radRot = MathHelper.Radians(Axis.TextBody.RotationAdjustedForTextVertical);
                        var sin = Math.Abs(Math.Sin(radRot));
                        var cos = Math.Abs(Math.Cos(radRot));
                        var width = Rectangle.Width;
                        maxWidth = Rectangle.Width / count;
                        maxHeight = ChartRenderer.ChartArea.Rectangle.Height / 3; //TODO: Check this value.
                        break;
                }
            }

            if(Axis.AxisType==eAxisType.Val)
            {
                maxWidth = ChartRenderer.ChartArea.Rectangle.Width / 3;
            }
            List<DrawingTextContainer> ret;
            if (AxisValues==null)
            {
                if(Axis.IsVertical)
                {
                    return AddTextboxesMultiVertical(shaper, fontSize, lineHeight, maxWidth, maxHeight, out widest, out highest);
                }
                else
                {
                    return AddTextboxesMultiHorizontal(shaper, fontSize, lineHeight, maxWidth, maxHeight, out widest, out highest);
                }
            }
            else
            {
                ret = AddTextboxes(shaper, fontSize, lineHeight, maxWidth, maxHeight, out widest, out highest);
            }
            

            if (Axis.IsVertical)
            {
                //If the axis is vertical, we need to adjust the left position of the textboxes to align them to the right and not have them overlap with the axis line.
                if (Axis.AxisTextboxPosition == eActualAxisPosition.Left)
                {
                    foreach (var tb in ret)
                    {
                        tb.Left += (widest - tb.Width);
                    }
                }
                else
                {
                    foreach (var tb in ret)
                    {
                        tb.Left += LeftMargin;
                    }
                }
            }
            else if (LabelOrientation == eTextOrientation.Horizontal && (IsDateAutoAxis || IsDateScale))
            {
                //Date axes: a label belongs to its date tick and is centred on it; lblAlgn only applies to text categories.
                //A dateAx is already centred in AddTextboxes (ticMarkX - width / 2); a catAx with dates starts at the tick.
                if (Axis.AxisType == eAxisType.Cat)
                {
                    foreach (var tb in ret)
                    {
                        tb.Left -= tb.Width / 2;
                    }
                }
            }
            else if (LabelOrientation == eTextOrientation.Horizontal && IsCatAx()) //Only apples when labels are horizontally aligned
            {
                //Align the axis labels according to the label alignment setting. This is only relevant for horizontal axis, vertical axis are always right aligned.
                var lblAlignment = (Axis as ExcelChartAxisStandard)?.LabelAlignment ?? OfficeOpenXml.eAxisLabelAlignment.Center;
                double majorWidth;
                majorWidth = Rectangle.Width / count;
                if (IsCrossBetween() == false)   //MidCat: labels centred on the tick mark
                {
                    foreach (var tb in ret)
                    {
                        switch (lblAlignment)
                        {
                            case eAxisLabelAlignment.Left:
                                tb.Left -= (tb.Width + majorWidth) / 2;
                                break;
                            case eAxisLabelAlignment.Center:
                                tb.Left -= tb.Width / 2;
                                break;
                            case eAxisLabelAlignment.Right:
                                tb.Left += (tb.Width + majorWidth) / 2;
                                break;
                        }
                    }
                }
                else
                {
                    foreach (var tb in ret)
                    {
                        switch (lblAlignment)
                        {

                            case eAxisLabelAlignment.Left:
                                tb.Left += tb.Width / 2;
                                break;
                            case eAxisLabelAlignment.Center:
                                tb.Left += majorWidth / 2 - tb.Width / 2;
                                break;
                            case OfficeOpenXml.eAxisLabelAlignment.Right:

                                tb.Left += majorWidth - tb.Width;
                                break;
                        }
                    }
                }
            }

            return ret;
        }

        private List<DrawingTextContainer> AddTextboxes(ITextShaper shaper, float fontSize, float lineHeight, double maxWidth, double maxHeight, out double widest, out double highest)
        {
            widest = highest = 0;
            var axisStyle = GetAxisStyleEntry();
            var ret = new List<DrawingTextContainer>();
            int labelSkip = LabelInterval;
            FillLabelsAsBand = false;
            _bandLeft = double.MaxValue;
            _bandRight = double.MinValue;
            _bandTop = double.MaxValue;
            _bandBottom = double.MinValue;

            for (var i = 0; i < AxisValues.Count; i++)
            {
                if (i % labelSkip != 0) continue;
                //var v = Values[i];
                var t = AxisValues[i];

                //An empty label has no size, as with ITextMeasurer.
                float width = string.IsNullOrEmpty(t) ? 0f : shaper.Shape(t).GetWidthInPoints(fontSize);
                float height = string.IsNullOrEmpty(t) ? 0f : lineHeight;

                var ticMarkX = GetAxisItemLeft(i);
                double majorTickMarkWidth;
                if (i + 1 < Values.Count)
                {
                    var nextTicMarkX = GetAxisItemLeft(i + 1);
                    //Abs neccesary for reversed axis
                    majorTickMarkWidth = Math.Abs(nextTicMarkX - ticMarkX);
                }
                else
                {
                    if (i > 0)
                    {
                        var prevTickMarkX = GetAxisItemLeft(i - 1);
                        majorTickMarkWidth = Math.Abs(ticMarkX - prevTickMarkX);
                    }
                    else
                    {
                        //There is only one axisValue as we are somehow both the first and last value
                        majorTickMarkWidth = maxWidth;
                    }
                }

                var xPosStart = ticMarkX;
                var xPosToMiddle = ticMarkX + (majorTickMarkWidth / 2d);

                var ticMarkY = GetAxisItemTop(i, width, height);

                double x, y;
                double availableTextLength;
                if (Axis.IsVertical || AutoAxisType==eAxisType.Val)
                {
                    availableTextLength = maxWidth;
                }
                else
                {
                    if (LabelOrientation == eTextOrientation.Vertical)
                    {
                        availableTextLength = maxWidth;
                    }
                    else if (LabelOrientation == eTextOrientation.Horizontal && IsCatAx() && IsDateAutoAxis == false)
                    {
                        //Text categories wrap within their slot(s); the calculator only picks horizontal when every word fits.
                        var slot = majorTickMarkWidth * labelSkip;
                        availableTextLength = Math.Min(width + LeftMargin + RightMargin, slot);
                    }
                    else
                    {
                        //A label owns the slots of the labels skipped after it.
                        availableTextLength = width + LeftMargin + RightMargin;
                    }
                }

                if (LabelOrientation == eTextOrientation.Horizontal)
                {
                    if (Axis.AxisType == eAxisType.Cat)
                    {
                        //Date should Not enter here
                        x = xPosStart;
                        y = ticMarkY;
                    }
                    else
                    {
                        if (Axis.IsVertical)
                        {
                            x = ticMarkX;
                            var ct = ChartRenderer.Chart.PlotArea.ChartTypes.First(x => x.XAxis?.Id == Axis.Id || x.YAxis?.Id == Axis.Id);                            
                            if ((ct??ChartRenderer.Chart).IsTypeBar())
                            {
                                y = ticMarkY;
                            }
                            else
                            {
                                y = ticMarkY - height / 2;
                            }
                        }
                        else
                        {
                            x = ticMarkX - (width / 2);
                            y = ticMarkY;
                        }
                    }
                }
                else
                {
                    var rot = GetLabelRotation();
                    if (Axis.IsVertical)
                    {
                        x = ticMarkX;
                        //Width becomes height post-rotation. We are currently pre-rotation.
                        y = ticMarkY - (width / 2);
                    }
                    else
                    {
                        //Temporary position. PlaceRotatedLabel sets the final one once the box is wrapped and rotated.
                        x = xPosStart;
                        y = 0;
                        //Excel does not wrap rotated labels to the slot width (see Epplus_Svg_Bar Axes|chart 22).
                        if (rot != 90 && rot != -90 && width > majorTickMarkWidth)
                        {
                            availableTextLength = width + RightMargin;
                        }
                    }
                }

                var tb = new DrawingTextContainer(ChartRenderer.RenderContext, Chart, Rectangle, DefaultFonts2007Style.Axis, x, y, availableTextLength, maxHeight + TopMargin + BottomMargin);
                tb.InnerRotationAnchor = EPPlus.DrawingRenderer.RenderItems.Textbox.RotationAnchor.Middle;
                tb.Stacked = IsStackedLabels;


                var p = Axis.TextBody.Paragraphs.FirstOrDefault();

                if (p != null)
                {
                    tb.ImportParagraph(p, 0, t);

                    //if (p.HorizontalAlignment != eTextAlignment.Center && Axis.AxisType != eAxisType.Val && (Axis.AxisPosition == eAxisPosition.Bottom || Axis.AxisPosition == eAxisPosition.Top))
                    //{
                    //    //Horizontal axises are always center aligned visually (by default. They Can be set left/right also custom angle is not truly center aligned)
                    //    //Should be broken out as input to ImportParagraph instead of changing the base item
                    //    tb.TextBody.Paragraphs.Last().HorizontalAlignment = TextAlignment.Center;
                    //}
                }
                else
                {
                    tb.AddText(t);
                    //tb.TextBody.Paragraphs.Last().HorizontalAlignment = TextAlignment.Center;
                }

                foreach (var innerPara in tb.TextBody.Paragraphs)
                {
                    if (LabelOrientation == eTextOrientation.Horizontal && IsCatAx() && IsDateAutoAxis == false)
                    {
                        innerPara.AddAdditionalWrappingChars(new[] { '-' });   //Excel also breaks category labels after a hyphen.
                    }
                    //Trigger re-wrap
                    innerPara.HorizontalAlignment = TextAlignment.Center;
                }

                //calculate bounds
                //Space-margin makes very close paragraphs look nicer
                tb.TextBody.RecalculateParagraphs(true);

                if (Axis.AxisPosition == eAxisPosition.Right)
                {
                    if (tb.TextBody.Paragraphs != null && tb.TextBody.Paragraphs.Count > 0)
                    {
                        tb.TextBody.Paragraphs[0].HorizontalAlignment = TextAlignment.Right;
                    }
                }

                //Size before rotation, used by PlaceRotatedLabel.
                var unrotatedWidth = tb.Width;
                var unrotatedHeight = tb.Height;
                tb.InnerRotation = GetLabelRotation();

                if (Axis.IsVertical == false && tb.InnerRotation != 0)
                {
                    //Slot centre for category/date axes with Between, otherwise the tick mark (MidCat, value axes such as in bar charts).
                    var anchorX = (IsCatAx() && IsDateAutoAxis == false && IsCrossBetween()) ? xPosToMiddle : xPosStart;
                    PlaceRotatedLabel(tb, unrotatedWidth, unrotatedHeight, anchorX);
                }
                else
                {
                    tb.AlignTopWithYPos();
                    //On a vertical axis the labels are right-aligned by Left + Width (see the IsVertical block that uses widest),
                    //which is the turned box's right edge only once it starts at Left. Unrotated labels already do (ContentOffset is 0).
                    if (Axis.IsVertical && tb.Stacked == false)
                    {
                        tb.AlignLeftWithXPos();
                    }
                }
                
                //Vertical category axis: centre on the category using the real height. GetAxisItemTop only knows one line,
                //so wrapped labels (long bar-chart categories) would otherwise hang below the middle of their slot.
                //This also applies to rotated labels, where tb.Height is the height of the rotated bounding box.
                if (Axis.IsVertical && IsCatAx())
                {
                    tb.Top = ticMarkY + height / 2 - tb.Height / 2;
                }

                //Horizontal axis, unrotated labels: start at the label gap from the edge nearest the plot area
                //and extend away from it (rotated labels are placed by PlaceRotatedLabel).
                if (Axis.IsVertical == false && tb.InnerRotation == 0)
                {
                    tb.Top = LabelsAbove ? Rectangle.Height - GetLabelGap() - tb.Height : GetLabelGap();
                }

                //Stacked labels are not rotated. Center them on the tick mark, or on the category when the axis crosses between categories.
                if (tb.Stacked)
                {
                    if (Axis.IsVertical)
                    {
                        var centreY = IsCatAx() ? ticMarkY + height / 2 : ticMarkY;
                        tb.Top = centreY - tb.Height / 2;
                    }
                    else
                    {
                        var anchorX = (IsCatAx() && IsDateAutoAxis == false && IsCrossBetween()) ? xPosToMiddle : xPosStart;
                        tb.Left = anchorX - tb.Width / 2;
                    }
                }

                ApplyDefaultLabelColor(tb);

                //Excel fills the whole label band behind diagonal/custom-angle labels, not each label (see ApplyLabelBandFill).
                if (Axis.IsVertical == false && tb.InnerRotation != 0 && Math.Abs(tb.InnerRotation) != 90)
                {
                    FillLabelsAsBand = true;
                }
                else
                {
                    tb.GetStyleBg().SetDrawingPropertiesFill(ChartRenderer.Theme, Axis.Fill, axisStyle?.FillReference.Color, UserSpaceSettings.UserSpaceOnUse_Global, DefaultFillColor);
                }

                if (widest < tb.Width)
                {
                    widest = tb.Width;
                }
                if (highest < tb.Height)
                {
                    highest = tb.Height;
                }

                ret.Add(tb);
            }
            return ret;
        }
        private List<DrawingTextContainer> AddTextboxesMultiHorizontal(ITextShaper shaper, float fontSize, float lineHeight, double maxWidth, double maxHeight, out double widest, out double highest)
        {
            widest = highest = 0;
            var axisStyle = GetAxisStyleEntry();
            var ret = new List<DrawingTextContainer>();
            int labelSkip = LabelInterval;
            //Horizontal labels in the first row are one line high. Rotated labels use the space left after the other rows.
            var heightFirstRow = LabelOrientation == eTextOrientation.Horizontal ? lineHeight : Rectangle.Height - (lineHeight * (AxisValuesMulti[0].Length - 1));
            var firstItem = (string[])AxisValuesMulti.First();
            var isTopRow = true;
            var heightAdd = 0D;
            var majorSize = Rectangle.Width / AxisValuesMulti.Count;
            var margin = _multiLevelGrouped ? fontSize * 0.5 : 0D; //margin between lines, Excel has none when there are no groups.
            //Labels ending with the ellipsis of left out levels. Excel aligns them without the ellipsis.
            var ellipsisBoxes = new List<DrawingTextContainer>();
            for (int j = firstItem.Length - 1; j >= 0; j--)
            {
                var emptyCells = 0;
                DrawingTextContainer tb = null;
                var tbIndex = -1;
                for (var i = 0; i < AxisValuesMulti.Count; i++)
                {
                    if (isTopRow && i % labelSkip != 0) continue;
                    var items = AxisValuesMulti[i];

                    if (isTopRow == false && i + 1 < AxisValuesMulti.Count && string.IsNullOrEmpty(AxisValuesMulti[i][j]))
                    {
                        emptyCells++;
                        continue;
                    }
                    else if (isTopRow == false && tb != null)
                    {
                        if (AdjustEmptyCellsHorizontal(tb, i, j, emptyCells, majorSize) == false)
                        {
                            continue;
                        }
                        emptyCells = 0;
                    }

                    var v = ((object[])Values[i])[j];
                    var t = AxisValuesMulti[i][j];

                    //An empty label has no size, as with ITextMeasurer.
                    float width = string.IsNullOrEmpty(t) ? 0f : shaper.Shape(t).GetWidthInPoints(fontSize);
                    float height = string.IsNullOrEmpty(t) ? 0f : lineHeight;

                    double ticMarkX, ticMarkY;
                    double x, y;
                    ticMarkX = GetAxisItemLeft(i);
                    double majorTickMarkWidth;
                    if (i + 1 < Values.Count)
                    {
                        var nextTicMarkX = GetAxisItemLeft(i + 1);
                        majorTickMarkWidth = nextTicMarkX - ticMarkX;
                    }
                    else
                    {
                        if (i > 0)
                        {
                            var prevTickMarkX = GetAxisItemLeft(i - 1);
                            majorTickMarkWidth = ticMarkX - prevTickMarkX;
                        }
                        else
                        {
                            //There is only one axisValue as we are somehow both the first and last value
                            majorTickMarkWidth = 0;
                        }
                    }
                    ticMarkY = GetAxisItemTop(i, width, height) + heightAdd;

                    if (LabelOrientation == eTextOrientation.Horizontal || isTopRow == false)
                    {
                        x = ticMarkX;
                        y = ticMarkY;
                    }
                    else
                    {
                        double rot;
                        if (LabelOrientation == eTextOrientation.Custom)
                        {
                            rot = Axis.TextBody?.RotationAdjustedForTextVertical ?? 0D;
                        }
                        else
                        {
                            rot = LabelOrientation == eTextOrientation.Diagonal ? -45 : -90;
                        }
                        double cos = Math.Cos(MathHelper.Radians(rot));
                        double sin = Math.Sin(MathHelper.Radians(rot));

                        if (LabelOrientation == eTextOrientation.Diagonal || (LabelOrientation == eTextOrientation.Custom && rot != 90))
                        {
                            if (width < majorTickMarkWidth)
                            {
                                x = ticMarkX;
                            }
                            else
                            {
                                x = ticMarkX - ((height / 2) * cos);
                            }

                            var midPointText = height / 2;
                            var halfHeightAfterRot = Math.Abs(((width / 2) * sin));
                            var heightPastY = halfHeightAfterRot - midPointText;

                            y = ticMarkY - heightPastY;
                        }
                        else if ((rot == 90 || rot == -90))
                        {
                            x = ticMarkX;
                            y = ticMarkY - (width / 2);
                        }
                        else
                        {
                            x = ticMarkX - (height / 2);
                            if (Axis.ActualAxisPosition == eAxisPosition.Bottom)
                            {
                                y = ticMarkY + BottomMargin + 4;
                            }
                            else //Top
                            {
                                y = ticMarkY - TopMargin - 4;
                            }
                        }
                    }
                    if (isTopRow)
                    {
                        AddGroupLinesVertical(x, heightFirstRow + margin);
                        switch (Axis.LabelAlignment)
                        {
                            case eAxisLabelAlignment.Left:
                                break;
                            case eAxisLabelAlignment.Center:
                                x += (majorSize / 2) - (width / 2);
                                break;
                            case eAxisLabelAlignment.Right:
                                x += majorSize - width;
                                break;
                        }
                    }
                    else
                    {
                        AddGroupLinesVertical(x, lineHeight + margin + heightAdd);
                    }

                    tb = new DrawingTextContainer(ChartRenderer.RenderContext, Chart, Rectangle, DefaultFonts2007Style.Axis, x, y, GetMaxWidthForEmptyRows(maxWidth, isTopRow, i, j), maxHeight);
                    tbIndex = i;
                    tb.InnerRotationAnchor = EPPlus.DrawingRenderer.RenderItems.Textbox.RotationAnchor.Middle;
                    var p = Axis.TextBody.Paragraphs.FirstOrDefault();

                    if (p != null)
                    {
                        tb.ImportParagraph(p, 0, t);
                        if (Axis.AxisType != eAxisType.Val &&
                            (Axis.AxisPosition == eAxisPosition.Bottom || Axis.AxisPosition == eAxisPosition.Top))
                        {
                            //Horizontal axes are always center aligned visually. Set on the rendered copy, never on the source paragraph.
                            foreach (var innerPara in tb.TextBody.Paragraphs)
                            {
                                innerPara.HorizontalAlignment = TextAlignment.Center;
                            }
                        }
                    }
                    else
                    {
                        tb.AddText(t);
                    }

                    tb.GetStyleBg().SetDrawingPropertiesFill(ChartRenderer.Theme, Axis.Fill, axisStyle?.FillReference.Color, UserSpaceSettings.UserSpaceOnUse_Global, DefaultFillColor);
                    ApplyDefaultLabelColor(tb);

                    if (widest < tb.Width)
                    {
                        widest = tb.Width;
                    }
                    if (highest < tb.Height)
                    {
                        highest = tb.Height;
                    }
                    ret.Add(tb);
                    if (j == 0 && _multiLevelsTrimmed && isTopRow == false && t.EndsWith("\u2026"))
                    {
                        ellipsisBoxes.Add(tb);
                    }
                }
                //A label in the outer rows is centered when the next label is reached. The label of the last category has no next label, so center it here.
                if (isTopRow == false && tb != null && tbIndex == AxisValuesMulti.Count - 1)
                {
                    AdjustEmptyCellsHorizontal(tb, AxisValuesMulti.Count, j, 0, majorSize);
                }
                if(isTopRow)
                {
                    heightAdd = heightFirstRow + margin;
                    isTopRow = false;
                }
                else
                {
                    heightAdd += lineHeight + margin;
                }
            }
            AlignWithoutEllipsis(shaper, fontSize, ellipsisBoxes);
            AddGroupLinesVertical(Rectangle.Width, heightAdd);
            return ret;
        }
        private List<DrawingTextContainer> AddTextboxesMultiVertical(ITextShaper shaper, float fontSize, float lineHeight, double maxWidth, double maxHeight, out double widest, out double highest)
        {
            var axisStyle = GetAxisStyleEntry();
            var ret = new List<DrawingTextContainer>();
            int labelSkip = LabelInterval;
            var firstItem = (string[])AxisValuesMulti.First();
            var isTopRow = true;
            var isVertical = Axis.IsVertical;
            var majorSize = (isVertical ? Rectangle.Height : Rectangle.Width) / AxisValuesMulti.Count;
            var margin = fontSize * 0.5; //margin between lines

            widest = GetFirstColTextWidest(shaper, fontSize, AxisValuesMulti);
            var widthAdd = widest+RightMargin;
            highest = 0;
            for (int j = firstItem.Length - 1; j >= 0; j--)
            {
                var emptyCells = 0;
                DrawingTextContainer tb = null;
                for (var i = 0; i < AxisValuesMulti.Count; i++)
                {
                    if (isTopRow && i % labelSkip != 0) continue;
                    var items = AxisValuesMulti[i];

                    if (isTopRow == false && i + 1 < AxisValuesMulti.Count && string.IsNullOrEmpty(AxisValuesMulti[i][j]))
                    {
                        emptyCells++;
                        continue;
                    }
                    else if (isTopRow == false && tb != null)
                    {
                        if (AdjustEmptyCellsVertical(tb, i, j, emptyCells, majorSize, widest) == false)
                        {
                            continue;
                        }
                        emptyCells = 0;
                    }

                    var v = ((object[])Values[i])[j];
                    var t = AxisValuesMulti[i][j];

                    //An empty label has no size, as with ITextMeasurer.
                    float width = string.IsNullOrEmpty(t) ? 0f : shaper.Shape(t).GetWidthInPoints(fontSize);
                    float height = string.IsNullOrEmpty(t) ? 0f : lineHeight;

                    double ticMarkX, ticMarkY;
                    double x, y;
                    ticMarkY = GetAxisItemTop(i, width, height);
                    ticMarkX = j * (lineHeight + LeftMargin);
                    x = ticMarkX;
                    y = ticMarkY;

                    tb = new DrawingTextContainer(ChartRenderer.RenderContext, Chart, Rectangle, DefaultFonts2007Style.Axis, x, y, GetMaxWidthForEmptyRows(maxWidth, isTopRow, i, j), maxHeight);
                    tb.InnerRotationAnchor = EPPlus.DrawingRenderer.RenderItems.Textbox.RotationAnchor.Middle;
                    if (isTopRow == false)
                    {
                        tb.TextBody.Rotation = -90;
                    }

                    var p = Axis.TextBody.Paragraphs.FirstOrDefault();

                    if (p != null)
                    {
                        tb.ImportParagraph(p, 0, t);
                    }
                    else
                    {
                        tb.AddText(t);
                    }

                    tb.GetStyleBg().SetDrawingPropertiesFill(ChartRenderer.Theme, Axis.Fill, axisStyle?.FillReference.Color, UserSpaceSettings.UserSpaceOnUse_Global, DefaultFillColor);
                    ApplyDefaultLabelColor(tb);
                    ret.Add(tb);
                    AddGroupLinesHorizontal(y+majorSize, widthAdd);
                }
                widthAdd += lineHeight + LeftMargin;
                isTopRow = false;
            }
            AddGroupLinesHorizontal(0, widthAdd- lineHeight - LeftMargin);
            return ret;
        }

        private double GetFirstColTextWidest(ITextShaper shaper, float fontSize, List<string[]> axisValuesMulti)
        {
            var widest = 0D;
            foreach(string[] v in AxisValuesMulti)
            {
                var t = v[v.Length - 1];
                var w = shaper.MeasureTextInPoints(t, fontSize);
                if(w > widest)
                {
                    widest = w;
                }
            }
            return widest;
        }

        private bool AdjustEmptyCellsHorizontal(DrawingTextContainer tb, int i, int j, int emptyCells, double majorWidth)
        {
            //center the text box in the middle of the empty cells.
            var left = GetAxisItemLeft(i - emptyCells - 1);
            if (i + 1 == AxisValuesMulti.Count && string.IsNullOrEmpty(AxisValuesMulti[i][j]))
            {
                switch (Axis.LabelAlignment)
                {
                    case eAxisLabelAlignment.Left:
                        tb.Left = left;
                        break;
                    case eAxisLabelAlignment.Center:
                        tb.Left = left + (majorWidth * (emptyCells + 2) / 2) - (tb.Width / 2);
                        break;
                    case eAxisLabelAlignment.Right:
                        tb.Left = left + majorWidth * (emptyCells + 2) - tb.Width;
                        break;
                }
                return false;
            }
            else
            {
                switch (Axis.LabelAlignment)
                {
                    case eAxisLabelAlignment.Left:
                        tb.Left = left;
                        break;
                    case eAxisLabelAlignment.Center:
                        tb.Left = left + (majorWidth * (emptyCells + 1) / 2) - (tb.Width / 2);
                        break;
                    case eAxisLabelAlignment.Right:
                        tb.Left = left + majorWidth * (emptyCells + 1) - tb.Width;
                        break;
                }
            }

            return true;
        }
        private bool AdjustEmptyCellsVertical(DrawingTextContainer tb, int i, int j, int emptyCells, double majorHeight, double widest)
        {
            //center the text box in the middle of the empty cells.
            var top = majorHeight * (AxisValuesMulti.Count-i); //GetAxisItemTop(i - emptyCells - 1, tb.Width, tb.Height);
            if (i + 1 == AxisValuesMulti.Count && string.IsNullOrEmpty(AxisValuesMulti[i][j]))
            {
                top -= majorHeight;
                switch (Axis.LabelAlignment)
                {
                    case eAxisLabelAlignment.Left:
                        tb.Top = top + majorHeight * (emptyCells + 2);
                        break;
                    case eAxisLabelAlignment.Center:
                        tb.Top = top + (majorHeight * (emptyCells + 2) / 2) + (tb.TextBody.RotatedHeight / 2);
                        break;
                    case eAxisLabelAlignment.Right:
                        tb.Top = top +  tb.TextBody.RotatedHeight;
                        break;
                }
                return false;
            }
            else
            {
                switch (Axis.LabelAlignment)
                {
                    case eAxisLabelAlignment.Left:
                        tb.Top = top + majorHeight * (emptyCells + 1);
                        break;
                    case eAxisLabelAlignment.Center:
                        tb.Top = top + (majorHeight * (emptyCells + 1) / 2) + (tb.TextBody.RotatedHeight / 2);
                        break;
                    case eAxisLabelAlignment.Right:
                        tb.Top = top + majorHeight * (emptyCells + 1) - tb.TextBody.RotatedHeight;
                        break;
                }
            }

            return true;
        }

        /// <summary>
        /// Excel aligns a label as if it had no ellipsis and adds the ellipsis after it.
        /// The boxes are aligned with the ellipsis, so move them by the part of the ellipsis width the alignment took.
        /// </summary>
        private void AlignWithoutEllipsis(ITextShaper shaper, float fontSize, List<DrawingTextContainer> boxes)
        {
            if (boxes.Count == 0) return;
            var ellipsisWidth = shaper.Shape("\u2026").GetWidthInPoints(fontSize);
            double shift;
            switch (Axis.LabelAlignment)
            {
                case eAxisLabelAlignment.Center:
                    shift = ellipsisWidth / 2;
                    break;
                case eAxisLabelAlignment.Right:
                    shift = ellipsisWidth;
                    break;
                default:
                    return;
            }
            foreach (var tb in boxes)
            {
                tb.Left += shift;
            }
        }
        private void AddGroupLinesVertical(double x, double length)
        {
            //Without groups Excel draws no lines between the labels, only the tick marks.
            if (_multiLevelGrouped == false) return;
            var li = new LineRenderItem(Rectangle) { X1 = x, X2 = x, Y1 = 0, Y2 = length };
            li.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, Axis.Border, ChartRenderer.Chart.StyleManager.Style?.Title.BorderReference.Color, Axis.Border.IsEmpty == true || Axis.Border.Fill.Style != eFillStyle.NoFill, GetDefaultBorderColor, 0.75);
            MultiCategoryLineRenderItems.Add(li);
        }
        private void AddGroupLinesHorizontal(double y, double length)
        {
            double x1, x2;
            if(Axis.ActualAxisPosition==eAxisPosition.Left)
            {
                x1 = Rectangle.Width - length;
                x2 = Rectangle.Width;
            }
            else
            {
                x1 = 0;
                x2 = length;
            }
            var li = new LineRenderItem(Rectangle) { X1 = x1, X2 = x2, Y1 = y, Y2 = y };
            li.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, Axis.Border, ChartRenderer.Chart.StyleManager.Style?.Title.BorderReference.Color, Axis.Border.IsEmpty == true || Axis.Border.Fill.Style != eFillStyle.NoFill, GetDefaultBorderColor, 0.75);
            MultiCategoryLineRenderItems.Add(li);
        }
        private double GetMaxWidthForEmptyRows(double maxWidth, bool isTopRow, int startIndex, int col)
        {
            if (isTopRow) return maxWidth;
            var i = startIndex+1;
            while (i < AxisValuesMulti.Count && string.IsNullOrEmpty(AxisValuesMulti[i][col]))
            {
                i++;
            }
            return maxWidth * (i-startIndex);
        }

        private bool IsCatAx()
        {
            return Axis.AxisType == eAxisType.Cat || (Axis.AxisType == eAxisType.Date && IsDateScale==false);
        }
        /// <summary>
        /// True if categories are drawn between tick marks. A missing crossing axis is treated as Between,
        /// matching GetAxisItemLeft, AddTickmarksLinear and GetPositionInPlotAreaLinear.
        /// </summary>
        private bool IsCrossBetween()
        {
            return Axis.CrossingAxis == null || Axis.CrossingAxis.CrossBetween == eCrossBetween.Between;
        }
        /// <summary>
        /// The rotation of the axis labels in degrees, matching what is applied to InnerRotation.
        /// </summary>
        private double GetLabelRotation()
        {
            var rot = Axis.TextBody?.RotationAdjustedForTextVertical ?? 0D;
            switch (LabelOrientation)
            {
                case eTextOrientation.Diagonal:
                    return rot == 0 ? -45 : rot;
                case eTextOrientation.Vertical:
                    if (IsStackedLabels) return 0;   //Each character is upright, see TextContainer.Stacked.
                    return Axis.TextBody?.VerticalText == eTextVerticalType.EastAsianVertical ? 90 : -90;
                case eTextOrientation.Custom:
                    return rot;
                default:
                    return 0;
            }
        }

        bool _isStackedLabels;
        /// <summary>
        /// True when the labels are drawn as stacked text, each character upright on a line of its own.
        /// Set by <see cref="UpdateValueScale"/> from the label texts. See <see cref="IsStackedLabelText"/>.
        /// </summary>
        private bool IsStackedLabels
        {
            get
            {
                return _isStackedLabels;
            }
        }
        /// <summary>
        /// True if labels with this text body and these texts are drawn stacked.
        /// wordArtVert and wordArtVertRtl are always stacked. eaVert is stacked only when no label contains Latin or
        /// other alphabetic letters; otherwise the labels are rotated 90°.
        /// </summary>
        /// <param name="tb">The text body of the axis</param>
        /// <param name="labels">The label texts</param>
        internal static bool IsStackedLabelText(ExcelTextBody tb, IEnumerable<string> labels)
        {
            if (tb == null) return false;
            if (tb.IsStackedText) return true;
            if (tb.VerticalText != eTextVerticalType.EastAsianVertical || labels == null) return false;
            foreach (var s in labels)
            {
                if (HasRotatedVerticalText(s)) return false;
            }
            return true;
        }
        /// <summary>
        /// True if the text contains alphabetic letters, such as Latin, Greek or Cyrillic, that eaVert text rotates instead of keeping upright.
        /// </summary>
        private static bool HasRotatedVerticalText(string s)
        {
            if (string.IsNullOrEmpty(s)) return false;
            foreach (var c in s)
            {
                if (c < '\u1100' && char.IsLetter(c)) return true;
            }
            return false;
        }
        /// <summary>
        /// Height of a stacked label in points: one line per character. Line breaks are not drawn.
        /// </summary>
        internal static double GetStackedHeight(string s, double lineHeight)
        {
            if (string.IsNullOrEmpty(s)) return 0D;
            var chars = 0;
            var e = System.Globalization.StringInfo.GetTextElementEnumerator(s);
            while (e.MoveNext())
            {
                var c = s[e.ElementIndex];
                if (c != '\r' && c != '\n') chars++;
            }
            return chars * lineHeight;
        }
        /// <summary>
        /// Gap between the axis line and the labels. Category and date axes scale it by lblOffset (100 = default).
        /// </summary>
        private double GetLabelGap()
        {
            var baseGap = LabelsAbove ? TopMargin : BottomMargin;
            if (AutoAxisType == eAxisType.Val) return baseGap;
            return baseGap * Axis.LabelOffset / 100D;
        }
        /// <summary>
        /// True when a horizontal axis draws its labels above the plot area. Follows tickLblPos (high/low),
        /// so it can differ from ActualAxisPosition, which only gives the side of the axis line.
        /// </summary>
        private bool LabelsAbove => Axis.IsVertical == false && Axis.AxisTextboxPosition == eActualAxisPosition.Top;
        /// <summary>
        /// Positions a rotated label on a horizontal axis. The box rotates around its centre, so only the centre is set:
        /// horizontally, the edge of the text nearest the axis lines up with anchorX;
        /// vertically, the rotated bounding box starts at the label gap from the axis line.
        /// </summary>
        /// <param name="w">Width of the wrapped label before rotation.</param>
        /// <param name="h">Height of the wrapped label before rotation.</param>
        private void PlaceRotatedLabel(DrawingTextContainer tb, double w, double h, double anchorX)
        {
            var rad = MathHelper.Radians(tb.InnerRotation);
            var cos = Math.Cos(rad);
            //The container's size is the turned box.
            var bboxHeight = tb.Height;
            var isTop = LabelsAbove;

            //Text direction is (cos, sin) in screen coordinates. On a bottom axis, negative rotation reads upwards,
            //so the end of the text is nearest the axis; positive rotation puts the start nearest. A top axis is the reverse.
            var endIsNearest = (tb.InnerRotation < 0) != isTop;
            var centerX = endIsNearest ? anchorX - (w / 2) * cos : anchorX + (w / 2) * cos;
            var gap = GetLabelGap();
            var centerY = isTop ? Rectangle.Height - gap - bboxHeight / 2 : gap + bboxHeight / 2;            
            var bboxWidth = tb.Width;
            LabelOverflowLeft = Math.Max(LabelOverflowLeft, -(centerX - bboxWidth / 2));

            _bandLeft = Math.Min(_bandLeft, centerX - bboxWidth / 2);
            _bandRight = Math.Max(_bandRight, centerX + bboxWidth / 2);
            _bandTop = Math.Min(_bandTop, centerY - bboxHeight / 2);
            _bandBottom = Math.Max(_bandBottom, centerY + bboxHeight / 2);

            tb.Left = centerX - w / 2;
            tb.Top = centerY - h / 2;
        }
        /// <summary>
        /// Uses the axis rectangle as one filled band behind all diagonal/custom-angle labels, as Excel does.
        /// Called when rendering, after ChartAxisTextBoxes has moved the rectangle into the label group,
        /// where it is drawn before (beneath) the labels.
        /// </summary>
        internal void ApplyLabelBandFill()
        {
            if (FillLabelsAsBand == false || _bandRight <= _bandLeft) return;

            Rectangle.Left = _bandLeft;
            Rectangle.Width = _bandRight - _bandLeft;
            //Only behind the labels: the gap between the axis line and the labels stays open, as in Excel.
            Rectangle.Top = _bandTop;
            Rectangle.Height = _bandBottom - _bandTop;
            Rectangle.Style.SetDrawingPropertiesFill(ChartRenderer.Theme, Axis.Fill, GetAxisStyleEntry()?.FillReference.Color, UserSpaceSettings.UserSpaceOnUse_Global, DefaultFillColor);
        }
        private double GetAxisItemLeft(int i)
        {
            if (Axis.IsVertical)
            {
                return 0;
            }
            else
            {
                var count = AxisValues?.Count ?? AxisValuesMulti.Count;
                if (IsCatAx() && IsDateAutoAxis==false) //A text axis
                {
                    double majorWidth;
                    if (IsCrossBetween())
                    {
                        majorWidth = Rectangle.Width / count;
                    }
                    else
                    {
                        majorWidth = Rectangle.Width / (count - 1);
                    }
                    var majorTickStartingPosition = majorWidth * i;
                    if (Axis.Orientation == eAxisOrientation.MaxMin)
                    {
                        //Reversed: category 0 is at the right. Return the left edge of its slot (Between) or its tick (MidCat).
                        majorTickStartingPosition = IsCrossBetween() ? Rectangle.Width - majorWidth * (i + 1) : Rectangle.Width - majorWidth * i;
                    }
                    return majorTickStartingPosition;
                }
                else
                {
                    var min = ConvertUtil.GetValueDouble(Values);
                    var max = ConvertUtil.GetValueDouble(Values.Last());
                    var v = ConvertUtil.GetValueDouble(Values[i]);
                    double majorWidth;
                    if (Axis.LogBase.HasValue)
                    {
                        majorWidth = GetPositionInPlotarea(v);
                    }
                    else
                    {
                        if (IsCatAx() && IsDateSlotAxis)
                        {
                            majorWidth = Axis.Orientation == eAxisOrientation.MinMax
                                ? GetDateSlotPosition(v, Rectangle.Width, false)
                                : Rectangle.Width - GetDateSlotPosition(v, Rectangle.Width, false);
                        }
                        else if (Axis.Orientation == eAxisOrientation.MinMax)
                        {
                            if (IsCatAx())   
                            {
                                majorWidth = Rectangle.Width * (v - Min) / (Max - Min + 1);
                            }
                            else
                            {
                                majorWidth = Rectangle.Width * (v - Min) / (Max - Min);
                            }
                        }
                        else
                        {
                            if (IsDateAutoAxis || IsDateScale)
                            {
                                majorWidth = Rectangle.Width * (Max - v) / (Max - Min + 1);
                            }
                            else
                            {
                                majorWidth = Rectangle.Width * (Max - v) / (Max - Min);
                            }
                        }
                    }
                    return majorWidth;
                }
                //}
            }
        }

        private double GetAxisItemTop(int i, double width, double height)
        {
            var count = AxisValues?.Count ?? AxisValuesMulti.Count;
            if (Axis.ActualAxisPosition == eAxisPosition.Top)
            {
                switch (LabelOrientation)
                {
                    case eTextOrientation.Vertical:
                    case eTextOrientation.Diagonal:
                        return TopMargin;
                    default:
                        return Rectangle.Height - height - GetLabelGap();
                }
            }
            else if (Axis.ActualAxisPosition == eAxisPosition.Bottom)
            {
                switch(LabelOrientation)
                {
                    case eTextOrientation.Vertical:
                        if (Axis.LabelPosition == eTickLabelPosition.Low)
                        {
                            return Rectangle.Height - width;
                        }
                        else if (Axis.LabelPosition == eTickLabelPosition.NextTo)
                        {
                            return BottomMargin;
                        }
                        else
                        {
                            return 0;
                        }
                    case eTextOrientation.Diagonal:
                        if (Axis.LabelPosition == eTickLabelPosition.Low)
                        {
                            return Rectangle.Height - (width + height)* COS45;
                        }
                        else if (Axis.LabelPosition == eTickLabelPosition.NextTo)
                        {
                            return 0;
                        }
                        else
                        {
                            return 0;
                        }
                    default:
                        if (Axis.LabelPosition == eTickLabelPosition.Low)
                        {
                            return Rectangle.Height - height;
                        }
                        else if (Axis.LabelPosition == eTickLabelPosition.NextTo)
                        {
                            return GetLabelGap();
                        }
                        else //TODO:Add support for hight.
                        {
                            //var top = ChartRenderer.Plotarea.Group.Top + height;
                            //Rectangle.Height += Rectangle.Height - top;
                            //Rectangle.Top = top;
                            return 0;
                        }
                }
            }
            else
            {
                if (IsDateSlotAxis && Values != null && i < Values.Count)
                {
                    //A date axis has one slot per base unit (day, month or year). The label is centered on the slot of its date, as in Excel,
                    //not spread out evenly, since the labels are a major unit apart and the first label is in the first slot.
                    var v = ConvertUtil.GetValueDouble(Values[i]);
                    var center = GetDateSlotPosition(v, Rectangle.Height, false);
                    if (Axis.Orientation == eAxisOrientation.MinMax)
                    {
                        center = Rectangle.Height - center;  //The first date is at the bottom.
                    }
                    return center - height / 2;
                }
                else if (Axis.AxisType == eAxisType.Cat || Axis.AxisType == eAxisType.Date)
                {
                    var majorHeight = Rectangle.Height / count;
                    //Slot index counted from the top: normally category 0 is at the bottom, reversed (MaxMin) at the top.
                    var slotFromTop = Axis.Orientation == eAxisOrientation.MaxMin ? i : count - 1 - i;
                    return majorHeight * (slotFromTop + 0.5) - height / 2;
                }
                else
                {
                    var majorHeight = Rectangle.Height / (count-1);
                    if(Axis.Orientation==eAxisOrientation.MinMax)
                    {
                        return majorHeight * (count - i - 1);
                    }
                    else
                    {
                        return majorHeight * i;
                    }
                }
            }

        }

        private List<LineRenderItem> AddTickmarks(double units, eTimeUnit? dateUnit, double parentUnit, double tickMarkWidth, eAxisTickMark type)
        {
            var axisStyle = GetAxisStyleEntry();

            if((Axis.LogBase ?? 1) > 1)
            {
                return AddTickmarksLogarithmic(units, parentUnit, tickMarkWidth, type, axisStyle);
            }
            else
            {
                return AddTickmarksLinear(units, parentUnit, dateUnit, tickMarkWidth, type, axisStyle);
            }
        }

        private List<LineRenderItem> AddTickmarksLogarithmic(double units, double parentUnit, double tickMarkWidth, eAxisTickMark type, ExcelChartStyleEntry axisStyle)
        {
            var tms = new List<LineRenderItem>();

            GetTickmarkWidths(type, tickMarkWidth, out double tickMarkWidthInside, out double tickMarkWidthOutside);
            var diff = Max - Min;
            var logBase = (Axis.LogBase ?? 1);
            var isLogBase = logBase > 1;
            double d = Min;
            double minorUnit = 1;
            var maxPos = Max + units * 1e-12; //To avoid rounding errors when comparing d to maxPos, we add a small epsilon value to the comparison.

            var steps = 0;
            while (d <= maxPos)
            {
                //Safety-net
                steps++;
                if(Min <= 0 || steps >= MaxAxisSteps)
                {
                    break;
                }
                
                var addPosition = (d - Min);
                double x1, y1, x2, y2;
                switch (Axis.ActualAxisPosition)
                {
                    case eAxisPosition.Left:
                        y1 = y2 = GetPositionInPlotarea(d);
                        x1 = (float)-tickMarkWidthOutside;
                        x2 = (float)tickMarkWidthInside;
                        break;
                    case eAxisPosition.Right:
                        y1 = y2 = GetPositionInPlotarea(d);
                        x1 = (float)-tickMarkWidthInside;
                        x2 = (float)tickMarkWidthOutside;
                        break;
                    case eAxisPosition.Top:
                        x1 = x2 = GetPositionInPlotarea(d);
                        y1 = (float)-tickMarkWidthOutside;
                        y2 = (float)tickMarkWidthInside;
                        break;
                    case eAxisPosition.Bottom:
                        x1 = x2 = GetPositionInPlotarea(d);
                        y1 = (float)-tickMarkWidthInside;
                        y2 = (float)tickMarkWidthOutside;
                        break;
                    default:
                        throw new InvalidOperationException("Invalid axis position");
                }
                var tm = new LineRenderItem(ChartRenderer.Bounds);
                tm.X1 = x1;
                tm.Y1 = y1;
                tm.X2 = x2;
                tm.Y2 = y2;
                tm.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, Axis.Border, axisStyle?.BorderReference.Color, true, GetDefaultBorderColor, GetDefaultLineWidth());
                if (tm.Style.BorderWidth < 0.75) //Excel seems to have this as minimum width for tick marks, so we enforce it here to make sure they are visible.
                {
                    tm.Style.BorderWidth = 0.75;
                }
                tms.Add(tm);

                if (units == 0) break;
                if (double.IsNaN(parentUnit))
                {
                    d *= units;
                }
                else
                {
                    d += minorUnit;
                    if ((d%parentUnit)==0)
                    {
                        minorUnit *= parentUnit;
                    }
                }
            }
            ShrinkList(tms, AxisMaxItems);
            return tms;
        }

        private List<LineRenderItem> AddTickmarksLinear(double units, double parentUnit, eTimeUnit? dateUnit, double tickMarkWidth, eAxisTickMark type, ExcelChartStyleEntry axisStyle)
        {
            var tms = new List<LineRenderItem>();
            GetTickmarkWidths(type, tickMarkWidth, out double tickMarkWidthInside, out double tickMarkWidthOutside);

            double min, max;
            if (Axis.AxisType == eAxisType.Cat && IsDateAutoAxis == false)
            {
                if (AxisValues != null)
                {
                    min = 1;
                    if (IsCrossBetween())
                    {
                        max = AxisValues.Count;
                    }
                    else
                    {
                        max = AxisValues.Count - 1;
                    }
                }
                else
                {
                    min = 0;
                    max = 0;
                }
            }
            else
            {
                min = Min;
                max = Max;
            }

            var diff = IsCatAx() ? max - min + 1 : max - min;
            var maxPos = IsCatAx() ? max + 1 : max;
            double d = min;
            maxPos += units * 1e-12; //To avoid rounding errors when comparing d to maxPos, we add a small epsilon value to the comparison.
            bool skipTickmark = double.IsNaN(parentUnit) || parentUnit == units;
            //A date axis has one slot per base unit (day, month or year). The tick marks are on the slot borders, so a month is placed by its slot, not by its number of days.
            var isSlotAxis = IsDateSlotAxis;
            var baseUnit = isSlotAxis ? GetBaseUnit() : eTimeUnit.Days;
            var lastSlot = isSlotAxis ? ToDateSlot(Max, baseUnit) + 1 : 0D;

            var steps = 0;
            while ((isSlotAxis ? ToDateSlot(d, baseUnit) <= lastSlot : d <= maxPos) && steps++ < MaxAxisSteps)
            {
                var addPosition = (d - min);
                var fraction = isSlotAxis ? GetDateSlotPosition(d, 1D, true) : addPosition / diff;
                if (skipTickmark == false || addPosition % parentUnit != 0)
                {
                    double x1, y1, x2, y2;
                    switch (Axis.ActualAxisPosition)
                    {
                        case eAxisPosition.Left:
                            y1 = (float)(Rectangle.Height - (fraction * Rectangle.Height));
                            y1 = (float)(Rectangle.Height - (fraction * Rectangle.Height));
                            y2 = y1;
                            x1 = (float)-tickMarkWidthOutside;
                            x2 = (float)+tickMarkWidthInside;
                            break;
                        case eAxisPosition.Right:
                            y1 = (float)(Rectangle.Height - (fraction * Rectangle.Height));
                            y2 = y1;
                            x1 = (float)-tickMarkWidthInside;
                            x2 = (float)tickMarkWidthOutside;
                            break;
                        case eAxisPosition.Top:
                            x1 = (float)(fraction * Rectangle.Width);
                            x2 = x1;
                            y1 = (float)-tickMarkWidthOutside;
                            y2 = (float)+tickMarkWidthInside;
                            break;
                        case eAxisPosition.Bottom:
                            x1 = (float)(fraction * Rectangle.Width);
                            x2 = x1;
                            y1 = (float)-tickMarkWidthInside;
                            y2 = (float)tickMarkWidthOutside;
                            break;
                        default:
                            throw new InvalidOperationException("Invalid axis position");
                    }
                    var tm = new LineRenderItem(ChartRenderer.Bounds);
                    tm.X1 = x1;
                    tm.Y1 = y1;
                    tm.X2 = x2;
                    tm.Y2 = y2;
                    tm.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, Axis.Border, axisStyle?.BorderReference.Color, true, GetDefaultBorderColor, GetDefaultLineWidth());
                    if (tm.Style.BorderWidth < 0.75) //Excel seems to have this as minimum width for tick marks, so we enforce it here to make sure they are visible.
                    {
                        tm.Style.BorderWidth = 0.75;
                    }
                    tms.Add(tm);
                }
                if (units == 0) break;
                switch (dateUnit)
                {
                    case eTimeUnit.Years:
                        if (units >= 1D)
                        {
                            d = DateTime.FromOADate(d).AddYears((int)units).ToOADate();
                        }
                        else
                        {
                            var dt = DateTime.FromOADate(d);
                            d += (DateTime.IsLeapYear(dt.Year) ? 366 : 365) * units;
                        }
                        break;
                    case eTimeUnit.Months:
                        if (units >= 1D)
                        {
                            d = DateTime.FromOADate(d).AddMonths((int)units).ToOADate();
                        }
                        else
                        {
                            var dt = DateTime.FromOADate(d);
                            var days = DateTime.DaysInMonth(dt.Year, dt.Month) * units;
                            d += days;
                        }
                        break;
                    default:
                        d += units;
                        break;
                }
            }
            return tms;
        }

        private void GetTickmarkWidths(eAxisTickMark type, double tickMarkWidth, out double tickMarkWidthInside, out double tickMarkWidthOutside)
        {
            if (type == eAxisTickMark.In || type == eAxisTickMark.Cross)
            {
                tickMarkWidthInside = tickMarkWidth;
            }
            else
            {
                tickMarkWidthInside = 0;
            }

            if (type == eAxisTickMark.Out || type == eAxisTickMark.Cross)
            {
                tickMarkWidthOutside = tickMarkWidth;
            }
            else
            {
                tickMarkWidthOutside = 0;
            }

        }

        private bool IsMinorDateUnit(eTimeUnit dateUnit, double parentUnit, double d)
        {
            switch(dateUnit)
            {
                case eTimeUnit.Days:
                    return d % parentUnit != 0;
                case eTimeUnit.Months:
                    var minDt = DateTime.FromOADate(Min);
                    var dt = DateTime.FromOADate(d);
                    return minDt.Month % parentUnit != dt.Month % parentUnit;
                case eTimeUnit.Years:
                    minDt = DateTime.FromOADate(Min);
                    dt = DateTime.FromOADate(d);
                    return minDt.Year % parentUnit != dt.Year % parentUnit;
                default:
                    throw new InvalidOperationException("Invalid date unit");
            }
        }

        private List<RenderItem> AddGridlines(double units, double parentUnit, ExcelDrawingBorder lineItem, ExcelChartStyleEntry styleEntry)
        {
            var axisStyle = GetAxisStyleEntry();

            var points = GetGridLinePositions(units, parentUnit);

            float x1, y1, x2, y2;

            string id = "";
            var pa = ChartRenderer.Plotarea;
            switch (Axis.AxisPosition)
            {
                case eAxisPosition.Left:
                case eAxisPosition.Right:
                    id = $"x{(double.IsNaN(parentUnit) ? "Major" : "Minor")}GridLine";
                    y1 = (float)points.Last().Top;
                    y2 = y1;
                    x1 = (float)0;
                    x2 = (float)pa.Rectangle.Width;
                    points.Reverse(); //Reverse, so the for loop below gets the items in the correct order.
                    break;
                case eAxisPosition.Top:
                case eAxisPosition.Bottom:
                    id = $"y{(double.IsNaN(parentUnit) ? "Major" : "Minor")}GridLine";
                    x1 = (float)points[0].Left;
                    x2 = x1;
                    y1 = 0;
                    y2 = (float)pa.Rectangle.Height;
                    break;
                default:
                    throw new InvalidOperationException("Invalid axis position");
            }

            var tm = new LineRenderItem(ChartRenderer.Bounds);
            tm.X1 = x1;
            tm.Y1 = y1;
            tm.X2 = x2;
            tm.Y2 = y2;
            //Minor gridlines have a lighter default than the axis line (text 1 at 50%, #BCBCBC with the default theme).
            Func<Color?> defaultColor = double.IsNaN(parentUnit) ? (Func<Color?>)GetDefaultBorderColor : () => GetDefaultBorderColorForElement(ChartRenderer.Theme, ChartElement.MinorGridLines, (int)Chart.Style);
            tm.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, lineItem, styleEntry?.BorderReference.Color, true, defaultColor, GetDefaultLineWidth());
            tm.Style.DefId = id;

            var tms = new List<RenderItem>();

            tms.Add(tm);

            for (int i = 1; i < points.Count; i++)
            {
                var refItem = new UseReferenceRenderItem(ChartRenderer.Bounds, "#" + id);
                if (Axis.IsVertical)
                {
                    refItem.X = 0f;
                    refItem.Y = points[i].Top;
                }
                else
                {
                    refItem.X = points[i].Left;
                    refItem.Y = 0f;
                }
                tms.Add(refItem);
            }


            return tms;
        }

        private List<TranformPoint> GetGridLinePositions(double units, double parentUnit)
        {
            if ((Axis.LogBase ?? 1) > 1)
            {
                var list = GetGridLinePositionsLogarithmic(units, parentUnit);
                if (double.IsNaN(parentUnit))
                {
                    ShrinkList(list, AxisMaxItems);
                }
                return list;
            }
            return GetGridLinePositionsLinear(units);
        }

        private List<TranformPoint> GetGridLinePositionsLogarithmic(double units, double parentUnit)
        {
            var pa = ChartRenderer.Plotarea;
            var points = new List<EPPlus.Graphics.TranformPoint>();
            var group = ChartRenderer.Plotarea.Group;
            var minorUnit = 1D;
            var maxPos = Max + units * 1e-12; //To avoid rounding errors when comparing d to maxPos, we add a small epsilon value to the comparison.
            var d = Min;

            var steps = 0;
            while (d <= maxPos)
            {
                //Safety-net
                steps++;
                if(Min <= 0 || steps >= MaxAxisSteps)
                {
                    break;
                }
                switch (Axis.AxisPosition)
                {
                    case eAxisPosition.Left:
                    case eAxisPosition.Right:
                        var y = GetPositionInPlotarea(d);
                        points.Add(new TranformPoint(0f, y));
                        break;
                    case eAxisPosition.Top:
                    case eAxisPosition.Bottom:
                        var x = GetPositionInPlotarea(d);
                        points.Add(new TranformPoint(x, 0f));
                        break;
                    default:
                        throw new InvalidOperationException("Invalid axis position.");
                }
                if (units == 0) break;
                if(double.IsNaN(parentUnit))
                {
                    d *= units;
                }
                else
                {
                    if (double.IsNaN(parentUnit))
                    {
                        d *= units;
                    }
                    else
                    {
                        d += minorUnit;
                        if ((d % (minorUnit * parentUnit)) == 0)
                        {
                            minorUnit *= parentUnit;
                        }
                    }
                }
            }
            return points;
        }

        private List<TranformPoint> GetGridLinePositionsLinear(double units)
        {
            if (IsCatAx() && IsDateSlotAxis && GetBaseUnit() == eTimeUnit.Days)
            {
                return GetDateSlotGridLinePositions(units);
            }
            double min;
            if (IsCount)
            {
                min = 0;
            }
            else
            {
                min = Min;
            }
            var pa = ChartRenderer.Plotarea;
            var diff = Max - min;

            var points = new List<EPPlus.Graphics.TranformPoint>();
            var group = ChartRenderer.Plotarea.Group;

            if (units <= 0 || double.IsNaN(units)) return points;
            for (double d = min; d <= Max + units * 1e-12 && points.Count < MaxAxisSteps; d += units)
            {
                switch (Axis.AxisPosition)
                {
                    case eAxisPosition.Left:
                    case eAxisPosition.Right:
                        points.Add(new EPPlus.Graphics.TranformPoint(0f, (float)(pa.Rectangle.Height - ((d - min) / diff * pa.Rectangle.Height))));
                        break;
                    case eAxisPosition.Top:
                    case eAxisPosition.Bottom:
                        var xValue = (float)(((d - min) / diff * pa.Rectangle.Width));
                        points.Add(new EPPlus.Graphics.TranformPoint(xValue, 0f));
                        break;
                    default:
                        throw new InvalidOperationException("Invalid axis position.");
                }
                if (units == 0) break;
            }
            return points;
        }

        /// <summary>
        /// A date axis drawn between tick marks has one slot per day. The gridlines are on the slot edges, as the tick marks.
        /// </summary>
        private List<TranformPoint> GetDateSlotGridLinePositions(double units)
        {
            var pa = ChartRenderer.Plotarea;
            var slots = Math.Floor(Max) - Math.Floor(Min) + 1;
            var step = Math.Max(1D, Math.Round(units));
            var points = new List<TranformPoint>();
            for (double slot = 0; slot <= slots + 1e-9; slot += step)
            {
                var fraction = slot / slots;
                if (Axis.IsVertical)
                {
                    points.Add(new TranformPoint(0f, (float)(pa.Rectangle.Height - fraction * pa.Rectangle.Height)));
                }
                else
                {
                    points.Add(new TranformPoint((float)(fraction * pa.Rectangle.Width), 0f));
                }
            }
            return points;
        }

        private ExcelChartStyleEntry GetAxisStyleEntry()
        {
            ExcelChartStyleEntry axisStyle;
            switch (Axis.AxisType)
            {
                case eAxisType.Cat:
                case eAxisType.Date:
                    axisStyle = Chart.StyleManager.Style?.CategoryAxis;
                    break;
                case eAxisType.Serie:
                    axisStyle = Chart.StyleManager.Style?.SeriesAxis;
                    break;
                default:
                    axisStyle = Chart.StyleManager.Style?.ValueAxis;
                    break;
            }

            return axisStyle;
        }
        private double GetPositionInPlotareaLog(double val, bool startValue = false)
        {
            var diff = (Max - Min) + 1;
            double logMax = Math.Log(diff, Axis.LogBase.Value);
            double fraction = Math.Log(val, Axis.LogBase.Value);

            if (Axis.AxisPosition == eAxisPosition.Left || Axis.AxisPosition == eAxisPosition.Right)
            {
                return ChartRenderer.Plotarea.Rectangle.Height-(fraction / logMax * ChartRenderer.Plotarea.Rectangle.Height);
            }
            else
            {
                return fraction / logMax * ChartRenderer.Plotarea.Rectangle.Width;
            }                    
        }
        internal double GetPositionInPlotarea(double val, bool startValue=false, double slotSize=1)
        {
            val = SnapToBaseUnit(val);
            double pos;
            if (Axis.LogBase.HasValue)
            {
                pos = GetPositionInPlotareaLog(val, startValue);
            }
            else
            {
                pos = GetPositionInPlotAreaLinear(val, startValue);
            }

            if(Axis.Orientation==eAxisOrientation.MaxMin)
            {
                if(Axis.IsVertical)
                {
                    return ChartRenderer.Plotarea.Rectangle.Height-pos;
                }
                else
                {
                    return ChartRenderer.Plotarea.Rectangle.Width - pos;
                }
            }
            return pos;
        }

        private double GetPositionInPlotAreaLinear(double val, bool startValue)
        {
            if (Axis.AxisPosition == eAxisPosition.Left || Axis.AxisPosition == eAxisPosition.Right)
            {
                if (AutoAxisType == eAxisType.Cat && IsDateAutoAxis == false)
                {
                    var majorHeight = ChartRenderer.Plotarea.Rectangle.Height / Max;
                    if (startValue)
                    {
                        return majorHeight * val;
                    }
                    else
                    {
                        return majorHeight * val + (majorHeight / 2);
                    }
                }
                else if ((AutoAxisType == eAxisType.Date) && IsDateScale == false)
                {
                    //if (val < Min || val > Max) return double.NaN;
                    var diff = Max - Min + 1;
                    return (((val - Min) / diff * ChartRenderer.Plotarea.Rectangle.Height));
                }
                else
                {
                    //if (val < Min || val > Max) return double.NaN;
                    var diff = Max - Min;
                    return (Max - val) / diff * ChartRenderer.Plotarea.Rectangle.Height;
                }
            }
            else
            {
                if (Axis.AxisType == eAxisType.Cat && IsDateAutoAxis == false)
                {
                    double majorWidth = ChartRenderer.Plotarea.Rectangle.Width / Max;
                    if (IsCrossBetween())
                    {
                        majorWidth = ChartRenderer.Plotarea.Rectangle.Width / Max;
                    }
                    else
                    {
                        majorWidth = ChartRenderer.Plotarea.Rectangle.Width / (Max-1);

                    }
                    if (startValue)
                    {
                        return majorWidth * val;
                    }
                    else
                    {
                        if (IsCrossBetween())
                        {
                            return majorWidth * (val - 1) + (majorWidth / 2);
                        }
                        else
                        {
                            majorWidth = ChartRenderer.Plotarea.Rectangle.Width / (Max - 1);
                            return majorWidth * (val - 1);
                        }
                    }
                }
                else if (IsDateSlotAxis)
                {
                    if (val < Min || val > Max) return double.NaN;
                    return GetDateSlotPosition(val, ChartRenderer.Plotarea.Rectangle.Width, startValue);
                }
                else if ((AutoAxisType == eAxisType.Date) && IsDateScale == false)
                {
                    if (val < Min || val > Max) return double.NaN;
                    var diff = Max - Min + 1;
                    return (((val - Min) / diff * ChartRenderer.Plotarea.Rectangle.Width));
                }
                else
                {
                    if (val < Min || val > Max) return double.NaN;
                    var diff = Max - Min;
                    return (((val - Min) / diff * ChartRenderer.Plotarea.Rectangle.Width));
                }
            }
        }

        protected List<object> GetAxisValue(ExcelChartAxisStandard ax, RenderItem rect, out double? min, out double? max, out double? majorUnit, out eTimeUnit? dateUnit, out eTextOrientation orientation)
        {
            var options = new AxisOptions
            {
                LockedMin = ax.MinValue,
                LockedMax = ax.MaxValue,
                LockedInterval = ax.MajorUnit,
                LockedIntervalUnit = ax.MajorTimeUnit,
                AddPadding = ShouldHavePadding(),
                Axis = ax,
                IsStacked100 = Chart.IsTypePercentStacked(),
                ChartSize = rect,
                IsMulti = _isMulti
            };
            if (ax.AxisType == eAxisType.Val && ax.IsVertical && ChartRenderer.HorizontalAxis != null && ChartRenderer.HorizontalAxis != this)
            {
                options.ExtraLength = ChartRenderer.HorizontalAxis.GetMultiLevelExtraLength();
            }

            if(_values.Count==0)
            {
                min = null;
                max = null;
                majorUnit = null;
                dateUnit = null;
                orientation = eTextOrientation.Horizontal;
                return _values;
            }
            //All axis labels share the axis font. The shaper is obtained through the render context
            //so the family is substituted for the render target, matching the font used in the output.
            var mf = ax.Font.GetMeasureFont(DefaultFonts2007Style.Axis);
            var shaper = ChartRenderer.RenderContext.GetMeasurementShaper(new FontFormatBase(mf));
            var fontSize = mf.Size;

            if (AutoAxisType == eAxisType.Cat && IsCount == false && IsDateAutoAxis == false)
            {
                AxisScale res;
                if (ax.IsVertical)
                {
                    res = CategoryAxisScaleCalculator.CalculateVerticalAxisByHeight(ref _values, shaper, fontSize, options);
                }
                else
                {
                    res = CategoryAxisScaleCalculator.CalculateHorizontalAxisByWidth(ref _values, shaper, fontSize, options);
                }
                min = res.Min;
                max = res.Max;
                majorUnit = res.MajorInterval;
                dateUnit = null;
                orientation = res.TextOrientation;

                return res.DisplayValues;
            }

            var l = new List<object>();
            min = double.MaxValue;
            max = double.MinValue;
            foreach (var v in _values)
            {
                double d;
                object ov;
                if (v is object[] o)
                {
                    ov = o[3];
                }
                else
                {
                    ov = v;
                }
                d = ConvertUtil.GetValueDouble(ov, false, true);
                if (double.IsNaN(d))
                {
                    d = 0;
                }
                if (min > d)
                {
                    min = d;
                }
                if (max < d)
                {
                    max = d;
                }
            }

            var length = ax.AxisPosition == eAxisPosition.Left || ax.AxisPosition == eAxisPosition.Right ? ChartRenderer.Bounds.Height : ChartRenderer.Bounds.Width; //Fix and use plotarea width/height.
            if (IsCount)
            {
                for (int i = 1; i <= max; i++)
                {
                    l.Add(i);
                }
                var res = CategoryAxisScaleCalculator.CalculateHorizontalAxisByWidth(ref l, shaper, fontSize, options);

                min = res.Min;
                max = res.Max;
                majorUnit = res.MajorInterval;
                dateUnit = null;
                orientation = res.TextOrientation;

                return l.ToList();
            }
            if (ax.AxisType == eAxisType.Val)
            {
                AdjustminMaxFromChartObjects(ax, ref min, ref max);
            }
            //A value axis with a date format is scaled as numbers, as in Excel. Only category and date axes get a date scale.
            if ((IsDateAutoAxis || ax.IsDate) && ax.AxisType != eAxisType.Val)
            {
                AxisScale res;
                if (ax.IsVertical)
                {
                    res = DateAxisScaleCalculator.CalculateByWidthHeight(options.ChartSize.Height, min ?? 0D, max ?? 0D, shaper, fontSize, options);
                }
                else
                {
                    res = DateAxisScaleCalculator.CalculateByWidthAllowDiagonal(_values, min ?? 0D, max ?? 0D, shaper, fontSize, options);
                }

                orientation = res.TextOrientation;
                dateUnit = res.MajorDateUnit;
                majorUnit = res.MajorInterval;
                var dt = DateTime.FromOADate(res.Min);
                var maxDt = DateTime.FromOADate(res.Max);
                IsDateAutoAxis = true;
                IsDateScale = (dateUnit != eTimeUnit.Days || majorUnit > 1) && _values.Count > 31;

                while (dt <= maxDt && l.Count < MaxAxisSteps)
                {
                    l.Add(dt);
                    switch (res.MajorDateUnit ?? eTimeUnit.Days)
                    {
                        case eTimeUnit.Years:
                            dt = dt.AddYears(Math.Max(1, (int)res.MajorInterval));
                            break;
                        case eTimeUnit.Months:
                            dt = dt.AddMonths(Math.Max(1, (int)res.MajorInterval));
                            break;
                        case eTimeUnit.Days:
                            dt = dt.AddDays(Math.Max(1, (int)res.MajorInterval));
                            break;
                    }
                }

                min = res.Min;
                max = res.Max;
            }
            else
            {

                var res = ValueAxisScaleCalculator.Calculate(min ?? 0, max ?? 0, length, options, shaper, fontSize);
                //A log scale needs min > 0 and a base > 1, or v never passes max.
                if (ax.LogBase > 1 && res.MajorInterval > 1)
                {
                    for (var v = res.Min; Math.Round(v, 12) <= Math.Round(res.Max, 12) && l.Count < MaxAxisSteps; v *= res.MajorInterval)
                    {
                        l.Add(v);
                        if (res.MajorInterval == 0) break;
                    }
                }
                else if (res.MajorInterval > 0)
                {
                    var steps = Math.Floor(Math.Round((res.Max - res.Min) / res.MajorInterval, 9));
                    var count = (int)Math.Min(steps + 1, MaxAxisSteps);   //In double first, so a huge count can't overflow int.

                    for (var i = 0; i < count; i++)
                    { 
                        l.Add(res.Min + i * res.MajorInterval);            //No drift from adding a rounded step many times.
                        if (res.MajorInterval == 0) break;
                    }
                }


                min = res.Min;
                max = res.Max;
                majorUnit = res.MajorInterval;
                dateUnit = null;
                orientation = options.Axis.TextBody.RotationAdjustedForTextVertical !=0 ? eTextOrientation.Custom : eTextOrientation.Horizontal;
            }

            return l;
        }

        private void ShrinkList<T>(List<T> l, int max)
        {
            while(l.Count > max && l.Count > 2)
            { 
                var c = l.Count-1;
                for(int i=1;i<c--;i+=1)
                {
                    l.RemoveAt(i);
                }
            }
        }
        /// <summary>
        /// Adjust the min and max values based on the values in the chart objects, such as trendlines. This is needed to make sure that the trendlines are visible in the chart and not cut off because the axis scale is based on the data series only.
        /// </summary>
        /// <param name="min">The min value to adjust.</param>
        /// <param name="max">The max value to adjust.</param>
        private void AdjustminMaxFromChartObjects(ExcelChartAxisStandard ax, ref double? min, ref double? max)
        {
            foreach (var drawer in ChartRenderer.Plotarea.ChartTypeDrawers)
            {
                if (drawer.IsOnAxis(ax))
                {
                    if (drawer.SupportsTrendlines)
                    {
                        foreach (var tl in drawer.Trendlines)
                        {
                            foreach (var c in tl.Coordinates)
                            {
                                if (min > c.Y)
                                {
                                    min = c.Y;
                                }
                                if (max < c.Y)
                                {
                                    max = c.Y;
                                }
                            }
                        }
                    }
                    if(drawer.SupportsErrorBars && drawer.ErrorBars!=null)
                    {
                        foreach(var v in drawer.ErrorBars.Values)
                        {
                            if (v[0] < min)
                            {
                                min = v[0];
                            }
                            if (v[2] > max)
                            {
                                max = v[2];
                            }
                        }

                    }
                }
            }
        }

        private bool ShouldHavePadding()
        {
            return Axis.AxisType == eAxisType.Val || (Chart.IsTypeLine() && Axis.AxisType == eAxisType.Date);
        }

        internal override Color? GetDefaultFillColor()
        {
            return GetDefaultFillColorForElement(ChartRenderer.Theme, ChartElement.Axis, (int)Chart.Style);
        }

        internal override Color? GetDefaultBorderColor()
        {
            return GetDefaultBorderColorForElement(ChartRenderer.Theme, ChartElement.Axis, (int)Chart.Style, HasC14Style);
        }
        internal override Color? DefaultBorderColor => GetDefaultBorderColor();

        /// <summary>
        /// Default width in points of tick marks and gridlines without a width of their own.
        /// Without a c:style element, and with the legacy styles 1-40, Excel draws them 1 pt wide, otherwise 0.75 pt.
        /// </summary>
        /// <summary>
        /// The dark legacy styles 41-48 draw axis labels in white unless the axis sets its own font color.
        /// The text runs otherwise default to black, which is invisible on the black chart area.
        /// </summary>
        private void ApplyDefaultLabelColor(DrawingTextContainer tb)
        {
            if (GetLegacyStyleId((int)Chart.Style) <= 40 || Axis.Font.Fill.IsEmpty == false)
            {
                return;
            }
            var color = ChartRenderer.InbuiltStyleFontColor;
            if (color.HasValue == false)
            {
                return;
            }
            var colorString = $"#{color.Value.R:X2}{color.Value.G:X2}{color.Value.B:X2}";
            tb.TextBody.Style.FillColor = colorString;
            foreach (var paragraph in tb.TextBody.Paragraphs)
            {
                foreach (var run in paragraph.Runs)
                {
                    run.Style.FillColor = colorString;
                }
            }
        }

        private double GetDefaultLineWidth()
        {
            return IsLegacyLightStyle((int)Chart.Style) ? 1D : 0.75D;
        }



        /// <summary>
        /// If the axis is left or top, the position of the axis is adjusted by the size of the axis. 
        /// </summary>
        internal bool AdjustPosBySize { get; set; } = false;

        internal double GetAdjustedCrossesAt()
        {
            var crossAx = CrossingAxis;
            if(Axis.CrossingAxis !=null && Axis.CrossingAxis.CrossesAt.HasValue)
            {
                var ca = Axis.CrossingAxis.CrossesAt.Value;
                if (ca < crossAx.Min)
                {
                    return crossAx.Min;
                }
                else if(ca > crossAx.Max)
                {
                    return crossAx.Max;
                }
                else
                {
                    if(IsCount)
                    {
                        return ca-1;
                    }
                    return ca;
                }   
            }
            else
            {
                switch (Axis.Crosses)
                {
                    case eCrosses.Min:
                        return crossAx.Min;
                    case eCrosses.Max:
                        return crossAx.Max;
                    default:
                        return Math.Min(Math.Max(0,crossAx.Min), crossAx.Max);
                }
            }
        }
        internal ChartAxisRenderer CrossingAxis
        {
            get
            {
                if (ChartRenderer.HorizontalAxis == this)
                {
                    return ChartRenderer.VerticalAxis;
                }
                else if (ChartRenderer.VerticalAxis == this)
                {
                    return ChartRenderer.HorizontalAxis;
                }
                if (ChartRenderer.SecondHorizontalAxis == this)
                {
                    return ChartRenderer.SecondVerticalAxis;
                }
                else 
                {
                    return ChartRenderer.SecondHorizontalAxis;
                }
            }
        }
        internal double GetCrossesAt()
        {
            if (Axis.CrossesAt.HasValue)
            {
                var ca = Axis.CrossesAt.Value;
                if (ca < Min)
                {
                    return Min;
                }
                else if (ca > Max)
                {
                    return Max;
                }
                else
                {
                    if (IsCount)
                    {
                        return ca - 1;
                    }
                    return ca;
                }
            }
            else
            {
                switch (Axis.Crosses)
                {
                    case eCrosses.Min:
                        return Min;
                    case eCrosses.Max:
                        return Max;
                    default:
                        return Math.Min(Math.Max(0, Min), Max);
                }
            }
        }
        /// <summary>
        /// Excel places a value on a date axis at the start of its base unit: the time of day is ignored for days,
        /// the day for months, and the month for years. Points with the same date therefore share one position.
        /// </summary>
        private double SnapToBaseUnit(double val)
        {
            if (double.IsNaN(val) || (IsDateAutoAxis == false && IsDateScale == false)) return val;
            switch (GetBaseUnit())
            {
                case eTimeUnit.Months:
                    var m = DateTime.FromOADate(val);
                    return new DateTime(m.Year, m.Month, 1).ToOADate();
                case eTimeUnit.Years:
                    var y = DateTime.FromOADate(val);
                    return new DateTime(y.Year, 1, 1).ToOADate();
                default:
                    return Math.Floor(val);
            }
        }

        eTimeUnit? _baseUnit;

        private eTimeUnit CalculateBaseUnit()
        {
            if (Axis.BaseTimeUnit.HasValue) return Axis.BaseTimeUnit.Value;
            DateTime? prevDate = null;
            bool isMonth = false, isYear = false;
            int min = int.MaxValue, max = 0;
            var nullCount = 0;
            foreach (var v in Axis.GetAxisValues(out _, out _, out _, out _))
            {
                DateTime? d;
                if (v is Array[] a)
                {
                    d = ConvertUtil.GetValueDate(a[3]);
                }
                else
                {
                    d = ConvertUtil.GetValueDate(v);
                }
                if (d == null)
                {
                    nullCount++;
                    continue;
                }
                if (prevDate.HasValue)
                {
                    var dt = d.Value;
                    var pdt = prevDate.Value;
                    if (dt.Year == pdt.Year && dt.Month == pdt.Month)
                    {
                        return eTimeUnit.Days;
                    }
                    else if (dt.Month == pdt.AddMonths(nullCount + 1).Month && dt.Year == pdt.AddMonths(nullCount + 1).Year)
                    {
                        min = Math.Min(min, d.Value.Day);
                        max = Math.Max(max, d.Value.Day);
                        if (max - min > 4) return eTimeUnit.Days;
                        isMonth = true;
                    }
                    else if (d.Value.Year == prevDate.Value.AddYears((nullCount + 1)).Year && isMonth == false)
                    {
                        isYear = true;
                    }
                    else
                    {
                        isMonth = true;
                    }
                }
                nullCount = 0;
                prevDate = d.Value;
            }
            if (isYear && isMonth == false)
            {
                return eTimeUnit.Years;
            }
            if (isMonth)
            {
                return eTimeUnit.Months;
            }
            return eTimeUnit.Days;
        }

        internal eTimeUnit GetBaseUnit()
        {
            if (_baseUnit.HasValue == false) _baseUnit = CalculateBaseUnit();
            return _baseUnit.Value;
        }

        internal double GetAxisPosition(double cv)
        {
            if(cv <= Min)
            {
                if (Axis.CrossingAxis.ActualAxisPosition == eAxisPosition.Bottom)
                {
                    return ChartRenderer.Plotarea.Rectangle.Height;
                }
                else if (Axis.CrossingAxis.ActualAxisPosition == eAxisPosition.Right)
                {
                    return ChartRenderer.Plotarea.Rectangle.Width;
                }
                else
                {
                    return 0;
                }
            }
            else if (cv >= Max)
            {
                if (Axis.ActualAxisPosition == eAxisPosition.Top)
                {
                    return ChartRenderer.Plotarea.Rectangle.Height;
                }
                else if (Axis.ActualAxisPosition == eAxisPosition.Left)
                {
                    return ChartRenderer.Plotarea.Rectangle.Width;
                }
                else
                {
                    return 0;
                }
            }
            return GetPositionInPlotarea(cv);
        }
        /// <summary>
        /// Date axis drawn between tick marks: one slot per base unit, a value in the middle of its slot.
        /// </summary>
        private double GetDateSlotPosition(double val, double length, bool startValue)
        {
            var unit = GetBaseUnit();
            var slot = ToDateSlot(val, unit) - ToDateSlot(Min, unit);
            var slots = ToDateSlot(Max, unit) - ToDateSlot(Min, unit) + 1;
            return (slot + (startValue ? 0D : 0.5D)) / slots * length;
        }
        private static double ToDateSlot(double oaDate, eTimeUnit unit)
        {
            switch (unit)
            {
                case eTimeUnit.Years: return DateTime.FromOADate(oaDate).Year;
                case eTimeUnit.Months: var d = DateTime.FromOADate(oaDate); return d.Year * 12 + d.Month - 1;
                default: return Math.Floor(oaDate);
            }
        }
        private bool IsDateSlotAxis => (IsDateAutoAxis || IsDateScale) && Axis.AxisType != eAxisType.Val && IsCrossBetween();
    }
}