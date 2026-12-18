/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  04/22/2020         EPPlus Software AB       Added this class
 *************************************************************************************************/
using OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup.Sorting;
using OfficeOpenXml.FormulaParsing.Utilities;
using OfficeOpenXml.Style.XmlAccess;
using OfficeOpenXml.Utils.EnumUtils;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Xml;
using static OfficeOpenXml.Style.XmlAccess.ExcelNumberFormatXml;
namespace OfficeOpenXml.Drawing.Chart
{
    /// <summary>
    /// An axis for a standard chart. 
    /// </summary>
    public sealed class ExcelChartAxisStandard : ExcelChartAxis
    {
        internal readonly static string[] _schemaNodeOrderDateShared = new string[]
        {
            "axId",
            "scaling",
            "delete",
            "axPos",
            "majorGridlines",
            "minorGridlines",
            "title",
            "numFmt",
            "majorTickMark",
            "minorTickMark",
            "tickLblPos",
            "spPr",
            "txPr",
            "crossAx",
            "crosses",
            "crossesAt"
        };
        internal static string[] _schemaNodeOrderCat = new string[] { "auto", "lblAlgn", "lblOffset", "tickLblSkip", "tickMarkSkip", "noMultiLvlLbl", "extLst" };
        internal static string[] _schemaNodeOrderDate = new string[] { "auto", "lblOffset", "baseTimeUnit", "majorUnit", "majorTimeUnit", "minorUnit", "minorTimeUnit", "extLst" };
        internal static string[] _schemaNodeOrderSer = new string[] { "tickLblSkip", "tickMarkSkip", "extLst" };
        internal static string[] _schemaNodeOrderVal = new string[] { "crossBetween", "majorUnit", "minorUnit", "dispUnits", "extLst" };

        internal ExcelChartAxisStandard(ExcelChart chart, XmlNamespaceManager nameSpaceManager, XmlNode topNode, string nsPrefix, int index) : base(chart, nameSpaceManager, topNode, nsPrefix)
        {
            AddSchemaNodeOrder(new string[] { "axId", "scaling", "delete", "axPos", "majorGridlines", "minorGridlines", "title", "numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx", "crosses", "crossesAt", "crossBetween", "auto", "lblOffset", "baseTimeUnit", "majorUnit", "majorTimeUnit", "minorUnit", "minorTimeUnit", "tickLblSkip", "tickMarkSkip", "dispUnits", "noMultiLvlLbl", "logBase", "orientation", "max", "min" },
                ExcelDrawing._schemaNodeOrderSpPr);

            Index = index;
        }
        internal override string Id
        {
            get
            {
                return GetXmlNodeString("c:axId/@val");
            }
        }

        const string _majorTickMarkParent = "c:majorTickMark";
        const string _majorTickMark = $"{_majorTickMarkParent}/@val";
        /// <summary>
        /// Get or Sets the major tick marks for the axis. 
        /// </summary>
        public override eAxisTickMark MajorTickMark
        {
            get
            {
                var v = GetXmlNodeString(_majorTickMark);
                if (string.IsNullOrEmpty(v))
                {
                    //Excel shows cross both when c:majorTickMark is missing and when it has no val attribute.
                    return eAxisTickMark.Cross;
                }
                else
                {
                    try
                    {
                        return (eAxisTickMark)Enum.Parse(typeof(eAxisTickMark), v, true);
                    }
                    catch
                    {
                        return eAxisTickMark.Cross;
                    }
                }
            }
            set
            {
                SetXmlNodeString(_majorTickMark, value.ToString().ToLower(CultureInfo.InvariantCulture));
            }
        }
        const string _minorTickMarkParent = "c:minorTickMark";
        const string _minorTickMark = $"{_minorTickMarkParent }/@val";
        /// <summary>
        /// Get or Sets the minor tick marks for the axis. 
        /// </summary>
        public override eAxisTickMark MinorTickMark
        {
            get
            {
                var v = GetXmlNodeString(_minorTickMark);
                if (string.IsNullOrEmpty(v))
                {
                    //Excel shows cross both when c:minorTickMark is missing and when it has no val attribute.
                    return eAxisTickMark.Cross;
                }
                else
                {
                    try
                    {
                        return (eAxisTickMark)Enum.Parse(typeof(eAxisTickMark), v, true);
                    }
                    catch
                    {
                        return eAxisTickMark.Cross;
                    }
                }
            }
            set
            {
                SetXmlNodeString(_minorTickMark, value.ToString().ToLower(CultureInfo.InvariantCulture));
            }
        }
        private string AXIS_POSITION_PATH = "c:axPos/@val";
        /// <summary>
        /// Where the axis is located
        /// </summary>
        public override eAxisPosition AxisPosition
        {
            get
            {
                eAxisPosition pos;
                switch (GetXmlNodeString(AXIS_POSITION_PATH))
                {
                    case "b":
                        pos = eAxisPosition.Bottom;
                        break;
                    case "r":
                        pos = eAxisPosition.Right;
                        break;
                    case "t":
                        pos = eAxisPosition.Top;
                        break;
                    default:
                        pos = eAxisPosition.Left;
                        break;
                }
                return GetPositionFromChartType(pos);
            }
            internal set
            {
                SetXmlNodeString(AXIS_POSITION_PATH, value.ToString().ToLower(CultureInfo.InvariantCulture).Substring(0, 1));
            }
        }
        /// <summary>
        /// Excel places the category and value axes from the chart type and ignores an axPos that points the wrong way.
        /// For example a bar chart (barDir=bar) with the category axis at the bottom is still drawn with the categories to the left.
        /// The position is turned a quarter (bottom - left, top - right) when it does not match the chart type.
        /// </summary>
        private eAxisPosition GetPositionFromChartType(eAxisPosition pos)
        {
            var axisType = TopNode.LocalName;
            if (axisType != "catAx" && axisType != "dateAx" && axisType != "valAx") return pos;
            var categoriesVertical = IsCategoryAxisVerticalForChartType();
            if (categoriesVertical.HasValue == false) return pos;

            var shouldBeVertical = (axisType != "valAx") == categoriesVertical.Value;
            var isVertical = pos == eAxisPosition.Left || pos == eAxisPosition.Right;
            if (shouldBeVertical == isVertical) return pos;
            switch (pos)
            {
                case eAxisPosition.Bottom:
                    return eAxisPosition.Left;
                case eAxisPosition.Left:
                    return eAxisPosition.Bottom;
                case eAxisPosition.Top:
                    return eAxisPosition.Right;
                default:
                    return eAxisPosition.Top;
            }
        }
        /// <summary>
        /// True if the chart type that uses this axis has vertical categories (a bar chart with direction Bar), false for column, line, area and stock charts.
        /// Null if not known, for example for scatter and bubble charts where both axes are value axes.
        /// </summary>
        private bool? IsCategoryAxisVerticalForChartType()
        {
            var plotArea = _chart?.PlotArea;
            if (plotArea == null) return null;
            foreach (var ct in plotArea.ChartTypes)
            {
                if (ct.XAxis != this && ct.YAxis != this) continue;
                if (ct is ExcelBarChart bc) return bc.Direction == eDirection.Bar;
                if (ct.IsTypeLine() || ct.IsTypeArea() || ct.IsTypeStock()) return false;
                return null;
            }
            return null;
        }
        /// <summary>
        /// Returns the actual position of the axis, taking into account the position, crosses (min or max) and the orientation of the crossing axis. This affects how the tickmarks are drawn (inside/outside).
        /// For example, if the axis position is left and the crosses is high, the actual position will be to the right of the plotarea.
        /// If the crossing axis is reversed (MaxMin), the axis moves to the opposite side, as in Excel.
        /// </summary>
        public eAxisPosition  ActualAxisPosition
        {
            get
            {
                var ap = GetPositionFromCrosses();
                if (CrossingAxis?.Orientation == eAxisOrientation.MaxMin)
                {
                    switch (ap)
                    {
                        case eAxisPosition.Left:
                            return eAxisPosition.Right;
                        case eAxisPosition.Right:
                            return eAxisPosition.Left;
                        case eAxisPosition.Top:
                            return eAxisPosition.Bottom;
                        default:
                            return eAxisPosition.Top;
                    }
                }
                return ap;
            }
        }

        private eAxisPosition GetPositionFromCrosses()
        {
            {
                var ap = AxisPosition;
                if (ap == eAxisPosition.Left)
                {
                    if (Crosses == eCrosses.Max)
                    {
                        return eAxisPosition.Right;
                    }
                    else
                    {
                        return eAxisPosition.Left;
                    }
                }
                else if (ap == eAxisPosition.Bottom)
                {
                    if(Crosses == eCrosses.Max)
                    {
                        return eAxisPosition.Top;
                    }
                    else
                    {
                        return eAxisPosition.Bottom;
                    }
                }
                else if (ap == eAxisPosition.Right)
                {
                    if (Crosses == eCrosses.Min)
                    {
                        return eAxisPosition.Left;
                    }
                    else
                    {
                        return eAxisPosition.Right;
                    }
                }
                else
                {
                    if (Crosses == eCrosses.Min)
                    {
                        return eAxisPosition.Bottom;
                    }
                    else
                    { 
                        return eAxisPosition.Top;
                    }
                }
            }
        }
        /// <summary>
        /// Returns the actual position of the axis, taking into account the position and the label position. 
        /// For example, if the axis position is left and the label position is high, the actual position will be to the right of the plotarea.
        /// </summary>
        public eActualAxisPosition AxisTextboxPosition
        {
            get
            {
                var ap = ActualAxisPosition;
                if (ap == eAxisPosition.Left)
                {
                    if(LabelPosition == eTickLabelPosition.High)
                    {
                        return eActualAxisPosition.Right;
                    }
                    else
                    {
                        return eActualAxisPosition.Left;
                    }
                }
                else if (ap == eAxisPosition.Bottom)
                {
                    if (LabelPosition == eTickLabelPosition.High)
                    {
                        return eActualAxisPosition.Top;
                    }
                    else
                    {
                        return eActualAxisPosition.Bottom;
                    }
                }
                else if (ap == eAxisPosition.Right)
                {
                    if (LabelPosition == eTickLabelPosition.Low)
                    {
                        return eActualAxisPosition.Left;
                    }
                    else
                    {
                        return eActualAxisPosition.Right;
                    }

                    //if (LabelPosition == eTickLabelPosition.Low)
                    //{
                    //    var ax = _chart.Axis.FirstOrDefault(x => x.AxisPosition == eAxisPosition.Left);
                    //    if (ax?.LabelPosition == eTickLabelPosition.High)
                    //    {
                    //        return eActualAxisPosition.Left;
                    //    }
                    //    else
                    //    {
                    //        return eActualAxisPosition.LeftSecond;
                    //    }
                    //}
                    //else
                    //{
                    //    var ax = _chart.Axis.FirstOrDefault(x => x.AxisPosition == eAxisPosition.Left);
                    //    if (ax?.LabelPosition == eTickLabelPosition.High)
                    //    {
                    //        return eActualAxisPosition.RightSecond;
                    //    }
                    //    else
                    //    {
                    //        return eActualAxisPosition.Right;
                    //    }
                    //}
                }
                else  //Top
                {
                    if (LabelPosition == eTickLabelPosition.Low)
                    {
                        return eActualAxisPosition.Bottom;
                    }
                    else
                    {
                        return eActualAxisPosition.Top;
                    }
                    //if (LabelPosition == eTickLabelPosition.Low)
                    //{
                    //    var ax = _chart.Axis.FirstOrDefault(x => x.AxisPosition == eAxisPosition.Bottom);
                    //    if (ax.LabelPosition == eTickLabelPosition.High)
                    //    {
                    //        return eActualAxisPosition.Bottom;
                    //    }
                    //    else
                    //    {
                    //        return eActualAxisPosition.BottomSecond;
                    //    }
                    //}
                    //else
                    //{
                    //    var ax = _chart.Axis.FirstOrDefault(x => x.AxisPosition == eAxisPosition.Bottom);
                    //    if (ax?.LabelPosition == eTickLabelPosition.High)
                    //    {
                    //        return eActualAxisPosition.TopSecond;
                    //    }
                    //    else
                    //    {
                    //        return eActualAxisPosition.Top;
                    //    }
                    //}
                }
            }
        }

        /// <summary>
        /// Chart axis title
        /// </summary>
        public new ExcelChartTitleStandard Title
        {
            get
            {
                return (ExcelChartTitleStandard)GetTitle();
            }
        }
        /// <summary>
        /// True if the axis has a title.
        /// </summary>
        public override bool HasTitle
        {
            get
            {
                return TopNode.SelectSingleNode("c:title", NameSpaceManager) != null;
            }
        }
        internal override ExcelChartTitle GetTitle()
        {
            if (_title == null)
            {
                AddTitleNode();
                
                _title = new ExcelChartTitleStandard(_chart, NameSpaceManager, TopNode, "c", "title", 0); //Stop putting 'IsVertical ? 270 : 0' here. Excel does not do that. It's based on textDirection not being vertical
            }
            return _title;
        }
        const string _minValuePath = "c:scaling/c:min/@val";
        /// <summary>
        /// Minimum value for the axis.
        /// Null is automatic
        /// </summary>
        public override double? MinValue
        {
            get
            {
                return GetXmlNodeDoubleNull(_minValuePath);
            }
            set
            {
                if (value == null)
                {
                    DeleteNode(_minValuePath, true);
                }
                else
                {
                    SetXmlNodeString(_minValuePath, ((double)value).ToString(CultureInfo.InvariantCulture));
                }
            }
        }
        const string _maxValuePath = "c:scaling/c:max/@val";
        /// <summary>
        /// Max value for the axis.
        /// Null is automatic
        /// </summary>
        public override double? MaxValue
        {
            get
            {
                return GetXmlNodeDoubleNull(_maxValuePath);
            }
            set
            {
                if (value == null)
                {
                    DeleteNode(_maxValuePath, true);
                }
                else
                {
                    SetXmlNodeString(_maxValuePath, ((double)value).ToString(CultureInfo.InvariantCulture));
                }
            }
        }
        const string _lblPos = "c:tickLblPos/@val";
        /// <summary>
        /// The Position of the labels
        /// </summary>
        public override eTickLabelPosition LabelPosition
        {
            get
            {
                var v = GetXmlNodeString(_lblPos);
                if (string.IsNullOrEmpty(v))
                {
                    return eTickLabelPosition.NextTo;
                }
                else
                {
                    try
                    {
                        return (eTickLabelPosition)Enum.Parse(typeof(eTickLabelPosition), v, true);
                    }
                    catch
                    {
                        return eTickLabelPosition.NextTo;
                    }
                }
            }
            set
            {
                string lp = value.ToString();
                SetXmlNodeString(_lblPos, lp.Substring(0, 1).ToLower(CultureInfo.InvariantCulture) + lp.Substring(1, lp.Length - 1));
            }
        }
        const string _crossesPath = "c:crosses/@val";
        /// <summary>
        /// Where the axis crosses
        /// </summary>
        public override eCrosses Crosses
        {
            get
            {
                var v = GetXmlNodeString(_crossesPath);
                if (string.IsNullOrEmpty(v))
                {
                    return eCrosses.AutoZero;
                }
                else
                {
                    try
                    {
                        return (eCrosses)Enum.Parse(typeof(eCrosses), v, true);
                    }
                    catch
                    {
                        return eCrosses.AutoZero;
                    }
                }
            }
            set
            {
                var v = value.ToString();
                v = v.Substring(0, 1).ToLower(CultureInfo.InvariantCulture) + v.Substring(1, v.Length - 1);
                SetXmlNodeString(_crossesPath, v);
            }

        }
        const string _crossBetweenPath = "c:crossBetween/@val";
        /// <summary>
        /// How the axis are crossed
        /// </summary>
        public override eCrossBetween CrossBetween
        {
            get
            {
                var v = GetXmlNodeString(_crossBetweenPath);
                if (string.IsNullOrEmpty(v))
                {
                    return eCrossBetween.Between;
                }
                else
                {
                    try
                    {
                        return (eCrossBetween)Enum.Parse(typeof(eCrossBetween), v, true);
                    }
                    catch
                    {
                        return eCrossBetween.Between;
                    }
                }
            }
            set
            {
                var v = value.ToString();
                v = v.Substring(0, 1).ToLower(CultureInfo.InvariantCulture) + v.Substring(1);
                SetXmlNodeString(_crossBetweenPath, v);
            }
        }
        const string _crossesAtPath = "c:crossesAt/@val";
        /// <summary>
        /// The value where the axis cross. 
        /// Null is automatic
        /// </summary>
        public override double? CrossesAt
        {
            get
            {
                return GetXmlNodeDoubleNull(_crossesAtPath);
            }
            set
            {
                if (value == null)
                {
                    DeleteNode(_crossesAtPath, true);
                }
                else
                {
                    SetXmlNodeString(_crossesAtPath, ((double)value).ToString(CultureInfo.InvariantCulture));
                }
            }
        }
        ExcelChartAxisStandard _crossingAxis=null;
        /// <summary>
        /// The crossing axis for this axis. For a value axis, this is the category axis and for a category axis this is the value axis.
        /// </summary>
        internal ExcelChartAxisStandard CrossingAxis
        {
            get
            {
                if (_crossingAxis == null)
                {
                    var cAxId = GetXmlNodeString("c:crossAx/@val");
                    if(string.IsNullOrEmpty(cAxId)==false)
                    {
                        _crossingAxis = _chart.Axis.Where(x => x.Id == cAxId).FirstOrDefault() as ExcelChartAxisStandard;
                    }
                }
                return _crossingAxis;
            }
        }
        /// <summary>
        /// If the axis is deleted
        /// </summary>
        public override bool Deleted
        {
            get
            {
                return GetXmlNodeBool("c:delete/@val");
            }
            set
            {
                SetXmlNodeBool("c:delete/@val", value);
            }
        }
        const string _ticLblPos_Path = "c:tickLblPos/@val";
        /// <summary>
        /// Position of the Lables
        /// </summary>
        public override eTickLabelPosition TickLabelPosition
        {
            get
            {
                string v = GetXmlNodeString(_ticLblPos_Path);
                if (v == "")
                {
                    return eTickLabelPosition.None;
                }
                else
                {
                    return (eTickLabelPosition)Enum.Parse(typeof(eTickLabelPosition), v, true);
                }
            }
            set
            {
                string v = value.ToString();
                v = v.Substring(0, 1).ToLower(CultureInfo.InvariantCulture) + v.Substring(1, v.Length - 1);
                SetXmlNodeString(_ticLblPos_Path, v);
            }
        }
        const string _label_alignment_path = "c:lblAlgn/@val";
        /// <summary>
        /// Set the alingment for the axis labels within the major tickmarks.
        /// </summary>
        public eAxisLabelAlignment LabelAlignment
        {
            get
            {
                switch(GetXmlNodeString(_label_alignment_path))
                {
                    case "l":
                        return eAxisLabelAlignment.Left;
                    case "r":
                        return eAxisLabelAlignment.Right;
                    default:
                        return eAxisLabelAlignment.Center;
                }
            }
            set
            {
                string v;
                switch (value)
                {
                    case eAxisLabelAlignment.Left:
                        v = "l";
                        break;
                    case eAxisLabelAlignment.Right:
                        v = "r";
                        break;
                    default:
                        v = "ctr";
                        break;
                }
                SetXmlNodeString(_label_alignment_path, v);
            }
        }
        const string _label_offset_path = "c:lblOffset/@val";
        /// <summary>
        /// Set the offset in whole percent between the labels and the axis.
        /// </summary>
        public int LabelOffset
        {
            get
            {
                return GetXmlNodeInt(_label_offset_path, 100);
            }
            set
            {
                SetXmlNodeInt(_label_offset_path, value, null, false);
            }
        }
        const string _displayUnitPath = "c:dispUnits/c:builtInUnit/@val";
        const string _custUnitPath = "c:dispUnits/c:custUnit/@val";
        /// <summary>
        /// The scaling value of the display units for the value axis
        /// </summary>
        public override double DisplayUnit
        {
            get
            {
                string v = GetXmlNodeString(_displayUnitPath);
                if (string.IsNullOrEmpty(v))
                {
                    var c = GetXmlNodeDoubleNull(_custUnitPath);
                    if (c == null)
                    {
                        return 0;
                    }
                    else
                    {
                        return c.Value;
                    }
                }
                else
                {
                    try
                    {
                        return (double)(long)Enum.Parse(typeof(eBuildInUnits), v, true);
                    }
                    catch
                    {
                        return 0;
                    }
                }
            }
            set
            {
                if (AxisType == eAxisType.Val && value >= 0)
                {
                    foreach (var v in Enum.GetValues(typeof(eBuildInUnits)))
                    {
                        if ((double)(long)v == value)
                        {
                            DeleteNode(_custUnitPath, true);
                            SetXmlNodeString(_displayUnitPath, ((eBuildInUnits)value).ToString());
                            return;
                        }
                    }
                    DeleteNode(_displayUnitPath, true);
                    if (value != 0)
                    {
                        SetXmlNodeString(_custUnitPath, value.ToString(CultureInfo.InvariantCulture));
                    }
                }
            }
        }
        const string _dispUnitLblPath = "dispUnits/c:dispUnitsLbl";
        private ExcelChartTitle _displayUnitTitle = null;
        /// <summary>
        /// A title associated with the display units. 
        /// </summary>
        public ExcelChartTitle DisplayUnitTitle
        {
            get
            {
                if (_displayUnitTitle==null)
                {
                    _displayUnitTitle = new ExcelChartTitleStandard(_chart, NameSpaceManager, TopNode, "c", _dispUnitLblPath, IsVertical ? 270 : 0);
                }
                return _displayUnitTitle;
            }
        }

        const string _majorUnitPath = "c:majorUnit/@val";
        const string _majorUnitCatPath = "c:tickLblSkip/@val";
        /// <summary>
        /// Major unit for the axis.
        /// Null is automatic
        /// </summary>
        public override double? MajorUnit
        {
            get
            {
                if (AxisType == eAxisType.Cat)
                {
                    return GetXmlNodeDoubleNull(_majorUnitCatPath);
                }
                else
                {
                    return GetXmlNodeDoubleNull(_majorUnitPath);
                }
            }
            set
            {
                if (value == null)
                {
                    DeleteNode(_majorUnitPath, true);
                    DeleteNode(_majorUnitCatPath, true);
                }
                else
                {
                    if (AxisType == eAxisType.Cat)
                    {
                        SetXmlNodeString(_majorUnitCatPath, ((double)value).ToString(CultureInfo.InvariantCulture));
                    }
                    else
                    {
                        SetXmlNodeString(_majorUnitPath, ((double)value).ToString(CultureInfo.InvariantCulture));
                    }
                }
            }
        }
        const string _majorTimeUnitPath = "c:majorTimeUnit/@val";
        /// <summary>
        /// Major time unit for the axis.
        /// Null is automatic
        /// </summary>
        public override eTimeUnit? MajorTimeUnit
        {
            get
            {
                var v = GetXmlNodeString(_majorTimeUnitPath);
                if (string.IsNullOrEmpty(v))
                {
                    return null;
                }
                else
                {
                    return v.ToEnum(eTimeUnit.Years);
                }
            }
            set
            {
                if (value.HasValue)
                {
                    SetXmlNodeString(_majorTimeUnitPath, value.ToEnumString());
                }
                else
                {
                    DeleteNode(_majorTimeUnitPath, true);
                }
            }
        }
        const string _minorUnitPath = "c:minorUnit/@val";
        const string _minorUnitCatPath = "c:tickMarkSkip/@val";
        /// <summary>
        /// Specifies how many tick marks shall be skipped before the next one shall be drawn on a category axis.
        /// </summary>
        internal double? TickMarksSkipped
        {
            get
            {
                return GetXmlNodeDoubleNull(_minorUnitCatPath);
            }
            set
            {
                SetXmlNodeString(_minorUnitCatPath, ((double)value).ToString(CultureInfo.InvariantCulture));
            }
        }
        /// <summary>
        /// Minor unit for the axis.
        /// Null is automatic
        /// </summary>
        public override double? MinorUnit 
        {
            get
            {
                if (AxisType == eAxisType.Cat)
                {
                    return GetXmlNodeDoubleNull(_minorUnitCatPath);
                }
                else
                {
                    return GetXmlNodeDoubleNull(_minorUnitPath);
                }
            }
            set
            {
                if (value == null)
                {
                    DeleteNode(_minorUnitPath, true);
                    DeleteNode(_minorUnitCatPath, true);
                }
                else
                {
                    if (AxisType == eAxisType.Cat)
                    {
                        SetXmlNodeString(_minorUnitCatPath, ((double)value).ToString(CultureInfo.InvariantCulture));
                    }
                    else
                    {
                        SetXmlNodeString(_minorUnitPath, ((double)value).ToString(CultureInfo.InvariantCulture));
                    }
                }
            }
        }
        const string _minorTimeUnitPath = "c:minorTimeUnit/@val";
        /// <summary>
        /// Minor time unit for the axis.
        /// Null is automatic
        /// </summary>
        public override eTimeUnit? MinorTimeUnit
        {
            get
            {
                var v = GetXmlNodeString(_minorTimeUnitPath);
                if (string.IsNullOrEmpty(v))
                {
                    return null;
                }
                else
                {
                    return v.ToEnum(eTimeUnit.Years);
                }
            }
            set
            {
                if (value.HasValue)
                {
                    SetXmlNodeString(_minorTimeUnitPath, value.ToEnumString());
                }
                else
                {
                    DeleteNode(_minorTimeUnitPath, true);
                }
            }
        }
        const string _baseTimeUnitPath = "c:baseTimeUnit/@val";
        /// <summary>
        /// The base time unit used for the data series.
        /// </summary>
        public eTimeUnit? BaseTimeUnit
        {
            get
            {
                var v = GetXmlNodeString(_baseTimeUnitPath);
                if (string.IsNullOrEmpty(v))
                {
                    return null;
                }
                else
                {
                    return v.ToEnum(eTimeUnit.Years);
                }
            }
            set
            {
                if (value.HasValue)
                {
                    SetXmlNodeString(_baseTimeUnitPath, value.ToEnumString());
                }
                else
                {
                    DeleteNode(_baseTimeUnitPath, true);
                }
            }
        }

        const string _logbasePath = "c:scaling/c:logBase/@val";
        /// <summary>
        /// The base for a logaritmic scale
        /// Null for a normal scale
        /// </summary>
        public override double? LogBase
        {
            get
            {
                return GetXmlNodeDoubleNull(_logbasePath);
            }
            set
            {
                if (value == null)
                {
                    DeleteNode(_logbasePath, true);
                }
                else
                {
                    double v = ((double)value);
                    if (v < 2 || v > 1000)
                    {
                        throw (new ArgumentOutOfRangeException("Value must be between 2 and 1000"));
                    }
                    SetXmlNodeString(_logbasePath, v.ToString("0.0", CultureInfo.InvariantCulture));
                }
            }
        }
        const string _orientationPath = "c:scaling/c:orientation/@val";
        /// <summary>
        /// Axis orientation
        /// </summary>
        public override eAxisOrientation Orientation
        {
            get
            {
                string v = GetXmlNodeString(_orientationPath);
                if (v == "")
                {
                    return eAxisOrientation.MinMax;
                }
                else
                {
                    return (eAxisOrientation)Enum.Parse(typeof(eAxisOrientation), v, true);
                }
            }
            set
            {
                string s = value.ToString();
                s = s.Substring(0, 1).ToLower(CultureInfo.InvariantCulture) + s.Substring(1, s.Length - 1);
                SetXmlNodeString(_orientationPath, s);
            }
        }

        internal override eAxisType AxisType
        {
            get
            {
                try
                {
                    var axType = TopNode.LocalName.Substring(0, TopNode.LocalName.Length - 2);
                    if (axType == "ser") return eAxisType.Serie;
                    return (eAxisType)Enum.Parse(typeof(eAxisType), axType, true);
                }
                catch
                {
                    return eAxisType.Val;
                }
            }
        }
        /// <summary>
        /// Adds the axis title and styles it according to the style selected in the StyleManager
        /// </summary>
        /// <param name="linkedCell">The cell linked to the title.</param>
        public void AddTitle(ExcelRangeBase linkedCell)
        {
            Title.LinkedCell = linkedCell;
            _chart.ApplyStyleOnPart(Title, _chart._styleManager?.Style?.AxisTitle);
        }
        /// <summary>
        /// The axis data is specified on the range data, not specified, for a date or category axis
        /// </summary>
        public bool Auto
        {
            get
            {
                return GetXmlNodeBool("c:auto/@val");
            }
            set
            {
                SetXmlNodeBool("c:auto/@val", value);
            }
        }
        ExcelLayout _layout = null;
        /// <summary>
        /// Contains layout properties, if the title is manually positioned.
        /// </summary>
        public ExcelLayout Layout
        {
            get
            {
                if (_layout == null)
                {
                    _layout = new ExcelLayout(NameSpaceManager, TopNode, "c:layout", "", SchemaNodeOrder);
                }
                return _layout;
            }
        }
        /// <summary>
        /// The index for the axis. 
        /// </summary>
        public int Index { get; private set; }
        internal bool IsDate
        {
            get
            {
                if (AxisType == eAxisType.Date)
                {
                    return true;
                }
                else
                {
                    var nf = new ExcelFormatTranslator(Format, 0);
                    if (nf.DataType == eFormatType.DateTime)
                    {
                        return true;
                    }
                }
                return false;
            }
        }

        internal bool IsYAxis 
        { 
            get
            {
                foreach(var ct in _chart.PlotArea.ChartTypes)
                {
                    if (ct.YAxis == this)
                    {
                        return true;
                    }
                }
                return false;
            }
        }
        internal bool IsXAxis
        {
            get
            {
                foreach (var ct in _chart.PlotArea.ChartTypes)
                {
                    if (ct.XAxis == this)
                    {
                        return true;
                    }
                }
                return false;
            }
        }


        internal override List<object> GetAxisValues(out bool isCount, out bool isNumeric, out bool isDate, out bool isMulti)
        {
            List<List<object>> values;
            GetSeriesValues(out isCount, out isMulti, out values);
            var dl = values.SelectMany(x => x).Distinct().ToList();
            if (isMulti)
            {
                isNumeric = isDate = false;
            }
            else
            {
                isNumeric = dl.Any(x => x == null || x.IsNumeric() || (x is object[] a && a[3].IsNumeric()));
                isDate = IsDate;

                if (isDate == false)
                {
                    var fv = dl.FirstOrDefault(x => x != null && !(x is object[] a && a[3] == null));
                    isDate = (fv is DateTime) || (fv is object[] a && a[3] is DateTime);
                }
                
                if (isDate)
                {
                    dl.RemoveAll(IsBlankCategory);   //Date axes place points by value; a blank slot has no date.
                }

                if (isNumeric && (AxisType == eAxisType.Val || isDate))
                {
                    if (dl[0] is object[])
                    {
                        dl = dl.OrderBy(x => ((object[])x)[3], new SortByComparer()).ToList();
                    }
                    else
                    {
                        dl.Sort();
                    }
                }
            }
            //Text categories keep their order. The renderer places category i from the right (horizontal) or the top (vertical) on a MaxMin axis,
            //so reversing them here would reverse the labels a second time.
            if (Orientation == eAxisOrientation.MaxMin && isMulti == false && (AxisType == eAxisType.Val || isDate))
            {
                dl.Reverse();
            }
            return dl;
        }

        internal void GetSeriesValues(out bool isCount, out bool isMultiLevel, out List<List<object>> values)
        {
            values = new List<List<object>>();
            isCount = false;
            List<object> pl = new List<object>();
            int ix = 0;
            isMultiLevel = false;
            //Excel takes the categories from the first series on the axis. The category ranges of the other series are ignored,
            //but a series with more values than there are categories adds blank category slots.
            ExcelChartSerie categorySerie = null;
            List<object> categoryList = null;
            string categoryHeaderText = null;
            foreach (var ct in _chart.PlotArea.ChartTypes)
            {
                var showHidden = ct.ShowHiddenData;
                foreach (var serie in ct.Series)
                {
                    var l = new List<object>();
                    if (AxisType == eAxisType.Cat && categorySerie != null)
                    {
                        if (ct.XAxis.Id == Id || ct.YAxis.Id == Id)
                        {
                            AddBlankCategorySlots(categoryList, categorySerie, categoryHeaderText, isMultiLevel, categoryList.Count, serie.ValueCount);
                        }
                        ix++;
                        continue;
                    }
                    if (AxisType == eAxisType.Cat)
                    {
                        if (string.IsNullOrEmpty(serie.XSeries) && (serie.NumberLiteralsX == null || serie.NumberLiteralsX.Length == 0) && (serie.StringLiteralsX == null || serie.StringLiteralsX?.Length == 0))
                        {
                            AddCountFromSeries(l, serie.Series, serie.NumberLiteralsY, serie.StringLiteralsY);
                            isCount = true;
                        }
                        else
                        {
                            if (ct.XAxis.Id == Id || ct.YAxis.Id == Id)
                            {
                                var headerText = serie.GetHeaderText(ix);
                                serie.AddFromSerie(l, true, true, new string[] { serie.HeaderAddress?.Address, headerText }, showHidden, out isMultiLevel);
                                AddBlankCategories(l, serie, headerText, isMultiLevel);
                                categorySerie = serie;
                                categoryList = l;
                                categoryHeaderText = headerText;
                            }
                            else
                            {
                                ix++;
                                continue;
                            }
                        }
                    }
                    else
                    {
                        if (ct.YAxis.Id == Id)
                        {
                            //AddFromSerie(l, serie.Series, serie.NumberLiteralsY, serie.StringLiteralsY, false, null, pl);
                            serie.AddFromSerie(l, false, false, null, showHidden, out isMultiLevel);
                        }
                        else if (ct.XAxis.Id == Id)
                        {
                            serie.AddFromSerie(l, true, false, null, showHidden, out isMultiLevel);
                        }
                        else
                        {
                            ix++;
                            continue;
                        }
                    }
                    values.Add(l);
                    pl = l;
                    ix++;
                }
            }
            if(_chart.IsTypeStacked() && IsYAxis)
            {
                CalculateStacked(values, false, _chart.IsTypeLine());
            }
            else if (_chart.IsTypePercentStacked() && IsYAxis)
            {
                CalculateStacked(values, true, _chart.IsTypeLine());
            }
        }
        internal const string BlankCategoryKey = "#BlankCategory";
        private static bool IsBlankCategory(object v)
                => v is object[] a && a[1] is string key && key.Contains(BlankCategoryKey);
        private static void AddBlankCategories(List<object> l, ExcelChartSerie serie, string headerText, bool isMultiLevel)
        {
            var categoryCount = serie.SeriesCount(true);
            var slotCount = serie.SeriesCount(false);   //max(category count, value count)
            AddBlankCategorySlots(l, serie, headerText, isMultiLevel, categoryCount, slotCount);
        }
        /// <summary>
        /// Adds blank category slots from index <paramref name="fromIndex"/> up to <paramref name="toIndex"/> (exclusive), keyed on the category serie.
        /// </summary>
        private static void AddBlankCategorySlots(List<object> l, ExcelChartSerie serie, string headerText, bool isMultiLevel, int fromIndex, int toIndex)
        {
            if (toIndex <= fromIndex) return;

            var isArrayEntry = l.Count == 0 || l[0] is object[];
            var levels = isMultiLevel && l.Count > 0 ? ((object[])l[0]).Length : 0;
            for (int i = fromIndex; i < toIndex; i++)
            {
                //GetUniqueValues keys on text + address, so each blank needs its own key, or they collapse into one slot.
                //The key is positional, so series that share the same ranges still share the blank slots.
                var key = serie.XSeries + BlankCategoryKey + i;
                if (isMultiLevel)
                {
                    if (levels == 0) return;
                    var arr = new object[levels];
                    for (int lvl = 0; lvl < levels; lvl++)
                    {
                        arr[lvl] = new object[] { "", key, headerText, null };
                    }
                    l.Add(arr);
                }
                else if (isArrayEntry)
                {
                    l.Add(new object[] { "", key, headerText, null });
                }
                else
                {
                    l.Add("");   //Literal categories are not deduplicated.
                }
            }
        }
        internal static void CalculateStacked(List<List<object>> values, bool isPercent, bool isLine)
        {
            for (int i = 0; i < values[0].Count; i++)
            {
                double rowAbsSum = 0;
                if (isPercent)
                {
                    //Get the sum of the absolute values for the row for percent stacked charts
                    for (int k = 0; k < values.Count; k++)
                    {
                        var v = values[k][i];
                        if (ConvertUtil.IsExcelNumeric(v))
                        {
                            rowAbsSum += Math.Abs(ConvertUtil.GetValueDouble(v, true, true));
                        }
                    }
                }

                //Calculate the stacked value for each series in the row. Positive and negative values are stacked separately, to show negative values from 0.
                double pv = 0D, nv=0D;
                for (int j=0;j < values.Count;j++)
                {
                    var val = values[j][i];
                    if (ConvertUtil.IsExcelNumeric(val))
                    {
                        double v = ConvertUtil.GetValueDouble(val, true, true);
                        double d;
                        if(v > 0 || isLine)
                        {
                            d = pv + v;
                        }
                        else
                        {
                            d = nv + v;
                        }
                        if (isPercent)
                        {
                            if (rowAbsSum != 0)
                            {
                                values[j][i] = d / rowAbsSum;
                            }
                            else
                            {
                                values[j][i] = 0;
                            }
                        }
                        else
                        {
                            values[j][i] = d;
                        }
                        if (d > 0 || isLine)
                        {
                            pv += v;
                        }
                        else
                        {
                            nv += v;
                        }
                    }
                }
            }
        }
        private void AddCountFromSeries(List<object> l, string address, double[] numberLiterals, string[] stringLiterals)
        {
            l.Add(1);
            if (numberLiterals?.Length > 0)
            {
                l.Add(numberLiterals.Length);
            }
            else if (stringLiterals?.Length > 0)
            {
                l.Add(stringLiterals.Length);
            }
            else
            {
                var a = new ExcelAddressBase(address);
                l.Add(Math.Max(a.Rows, a.Columns));
            }
        }
    }
}
