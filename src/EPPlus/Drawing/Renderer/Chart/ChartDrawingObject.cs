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
using EPPlus.DrawingRenderer.RenderItems.Textbox;
using EPPlus.DrawingRenderer.Svg;
using EPPlus.Fonts.OpenType.Utils;
using EPPlus.Graphics;
using EPPlusImageRenderer.RenderItems;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart.Defaults;
using OfficeOpenXml.Drawing.Style.Coloring;
using OfficeOpenXml.Drawing.Theme;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using tc = OfficeOpenXml.Utils.TypeConversion;

namespace EPPlusImageRenderer.Svg
{
    internal abstract class  ChartDrawingObjectWithBackground : ChartDrawingObject
    {
        internal RichTextFormatDrawing ShapeDefaultFont;

        protected ChartDrawingObjectWithBackground(ChartRenderer chart) : base(chart)
        {
            ShapeDefaultFont = chart.ShapeDefaultFont;
            //Fixes null ref but might be inaccurate for some objects...
            Rectangle = new RectRenderItem(chart.Bounds);
        }
        internal virtual RectRenderItem Rectangle { get; set; }
        internal void SetMargins(ExcelTextBody tb)
        {
            tb.GetInsetsOrDefaults(out double l, out double r, out double t, out double b);
            LeftMargin = l;
            RightMargin = r;
            TopMargin = t;
            BottomMargin = b;
        }
        internal double LeftMargin { get; set; }
        internal double RightMargin { get; set; }
        internal double TopMargin { get; set; }
        internal double BottomMargin { get; set; }
        /// <summary>
        /// Create a subGroup beneath the ParentGroup
        /// (Or beneath altOverrideBounds but add the renderitems to the parentGroup) This is strange and due to legacy
        /// </summary>
        /// <typeparam name="T">Some RenderItem type</typeparam>
        /// <param name="subGroupName">Class name of the subgroup for easier debugging</param>
        /// <param name="Items">The RenderItems to place within the group</param>
        /// <param name="parentGroup">The parent group of this item</param>
        protected void AddSubGroupingOfRenderItems<T>(string subGroupName, List<T> Items, GroupRenderItem parentGroup) where T : RenderItem
        {
            if (Items != null)
            {
                //Create subGroup
                var subGroup = new GroupRenderItem(parentGroup);
                subGroup.GroupDefaultFont = ShapeDefaultFont;
                subGroup.Name = subGroupName;

                //Add items to subGroup
                foreach (var renderItem in Items)
                {
                    subGroup.ChildObjects.Add(renderItem);
                }
            }
        }
    }
    internal abstract class ChartDrawingObject : DrawingObject
    {
        internal ChartRenderer ChartRenderer;
        internal ExcelChart Chart => (ExcelChart)ChartRenderer.Drawing;

        internal RenderContext RenderContext => ChartRenderer.RenderContext;
        internal ChartDrawingObject(ChartRenderer chart)
        {
            ChartRenderer = chart;
            //InitStyleColors();
        }
        /// <summary>
        /// Get the X serie values. If the values are not numeric, return a serie with the index values (1,2,3,...). Trendline calculation requires numeric X values, but Excel allows non-numeric X values for trendlines, in which case it uses the index values as X for calculation.
        /// </summary>
        /// <param name="xSerie">Input values</param>
        /// <returns>Output doubles</returns>
        internal List<double> GetXSerie(List<object> xSerie)
        {
            var l = new List<double>();
            for (int i = 0; i < xSerie.Count; i++)
            {
                if (ConvertUtil.IsExcelNumeric(xSerie[i]))
                {
                    l.Add(ConvertUtil.GetValueDouble(xSerie[i]));
                }
                else
                {
                    return xSerie.Select((x, index) => (double)(index + 1)).ToList();
                }
            }
            return l;
        }

        private static Color GetSchemeColorTint(ExcelTheme theme, eSchemeColor sColor, double tint = 0.0d)
        {
            if (tint < 0)
            {
                tint = 1 + tint;
            }
            else if (tint > 0)
            {
                tint = 1 - tint;
            }
            var schemeClr = tc.ColorConverter.GetSchemeColor(theme, sColor);
            var tintedSchemeColor = tc.ColorConverter.ApplyTintDrawing(schemeClr, tint);
            return tintedSchemeColor;
        }

        private Color GetThemeColorTint(eThemeSchemeColor themeColor, double tint = 0.0d)
        {
            var schemeClr = tc.ColorConverter.GetThemeColor(ChartRenderer.Theme, themeColor);
            var tintedSchemeColor = tc.ColorConverter.ApplyTintDrawing(schemeClr, tint);
            return tintedSchemeColor;
        }
        protected static RectRenderItem GetRectFromManualLayout(ChartRenderer sc, ExcelLayout layout, BoundingBox parent = null)
        {
            var bounds = parent ?? sc.Bounds;
            var rect = new RectRenderItem(parent);
            var ml = layout.ManualLayout;
            if (ml.LeftMode == eLayoutMode.Edge)
            {
                rect.Left = bounds.Width * (float)(layout.ManualLayout.Left ?? 0d) / 100d;
            }
            else
            {
                rect.Left = bounds.Width * (float)(ml.Left ?? 0d) / 100d;
                //TODO:Add factor from default position
            }

            //Width is always factor.
            rect.Width = bounds.Width * ml.GetWidth() / 100d;

            if (ml.LeftMode == eLayoutMode.Edge)
            {
                rect.Top = bounds.Height * (float)(layout.ManualLayout.Top ?? 0d) / 100d;
            }
            else
            {
                rect.Top = bounds.Height * (float)(ml.Top ?? 0d) / 100d;
                //TODO:Add factor from default position
            }
            //Height is always factor.
            rect.Height = bounds.Height * ml.GetHeight() / 100d;
            return rect;
        }

        /// <summary>
        /// Maps a c:style value to the legacy chart style 1-48. 101-148 maps to 1-48, a missing or unknown style maps to style 2.
        /// </summary>
        internal static int GetLegacyStyleId(int styleId)
        {
            if (styleId > 100 && styleId < 149)
            {
                styleId -= 100;
            }
            if (styleId <= 0 || styleId > (int)eChartStyle.Style48)
            {
                styleId = (int)eChartStyle.Style2;
            }
            return styleId;
        }

        /// <summary>
        /// All legacy styles 1-48 draw axis lines, tick marks and major gridlines in text 1, 1 pt wide.
        /// Verified for no c:style and styles 1, 2, 10, 17, 26, 32, 34 and 41.
        /// A missing or unknown style maps to style 2 (see GetLegacyStyleId), so this is currently always true.
        /// </summary>
        internal static bool IsLegacyLightStyle(int styleId)
        {
            return GetLegacyStyleId(styleId) <= 48;
        }

        /// <summary>
        /// Default line width in points for a line chart series with the legacy chart styles.
        /// Each row of eight styles has its own width: 1-8 = 3pt, 25-32 = 7pt, all other rows 5pt.
        /// Verified with styles 1, 2, 10, 17, 26, 32, 34 and 41.
        /// </summary>
        internal static double GetLegacyLineSeriesWidth(int styleId)
        {
            switch ((GetLegacyStyleId(styleId) - 1) / 8)
            {
                case 0:
                    return 3D;
                case 3:
                    return 7D;
                default:
                    return 5D;
            }
        }

        /// <summary>
        /// The default series (or varied data point) color for the legacy chart styles, or null if the chart has a chart color style part (cs:colorStyle).
        /// The style column (1-8 within each row of eight) decides the color:
        /// column 1 uses six greys and column 2 accent 1-6, both repeating every six series with a shade or tint per round (see ApplyLegacyRound),
        /// columns 3-8 use shades and tints of accent 1-6. A missing c:style is handled as style 2.
        /// </summary>
        /// <param name="theme">The theme</param>
        /// <param name="chart">The chart</param>
        /// <param name="index">The zero based series index</param>
        /// <param name="count">The number of series</param>
        /// <summary>
        /// The number of series in all chart types of the chart. The series index (c:idx) counts the series of all chart types,
        /// so a secondary chart type must be colored with the total count, not the count of its own chart type.
        /// </summary>
        internal static int GetLegacySeriesCount(ExcelChart chart)
        {
            var count = 0;
            foreach (var ct in chart.PlotArea.ChartTypes) count += ct.Series.Count;
            return Math.Max(count, chart.Series.Count);
        }

        internal static Color? GetLegacySeriesColor(ExcelTheme theme, ExcelChart chart, int index, int count)
        {
            if (chart.StyleManager?.ColorsManager != null)
            {
                return null;
            }
            var styleId = (int)chart.Style;
            var column = (GetLegacyStyleId(styleId) - 1) % 8;

            if (index < 0) index = 0;
            if (count > 0 && index >= count) index = count - 1;

            if (column == 0)
            {
                return GetLegacyGreySeriesColor(GetLegacyStyleId(styleId) > 40, index, count);
            }
            if (column == 1)
            {
                //Verified with a 6 series column chart and a 6 point pie chart in style 2: accent 1-6 shaded 0.77.
                var accent = tc.ColorConverter.GetSchemeColor(theme, eSchemeColor.Accent1 + (index % 6));
                return ApplyLegacyRound(accent, index, count);
            }

            var baseColor = tc.ColorConverter.GetSchemeColor(theme, eSchemeColor.Accent1 + (column - 2));
            if (count <= 1)
            {
                return baseColor;
            }

            //Measured from Excel: the series are spread evenly from a 0.7*(n-1)/(n+1) shade to the same tint, applied in linear light.
            //2 series: shade 0.77, tint 0.77. 3 series: shade 0.65, base, tint 0.65. 6 series: shade 0.5, 0.7, 0.9, tint 0.9, 0.7, 0.5.
            var variation = 0.7d * (2d * (index + 1) / (count + 1) - 1d);
            return ShadeTintLinear(baseColor, variation);
        }

        /// <summary>
        /// The six base greys of the grey styles, used like accent 1-6.
        /// </summary>
        private static readonly int[] LegacyGreys = { 0x61, 0xB3, 0x81, 0x50, 0x95, 0xDA };

        /// <summary>
        /// Series colors for the grey styles (column 1: styles 1, 9, 17, 25, 33 and 41).
        /// Series n uses base grey n mod 6. Each round of six series is shaded or tinted like the monochrome styles,
        /// spread over count / 6 + 1 rounds: up to 5 series the base greys are used as they are,
        /// 6-11 series shade the first round 0.77 and tint the second 0.77, 12-17 series use shade 0.65, base, tint 0.65, and so on.
        /// Verified against Excel for 1-8, 10 and 12 series (within one step per channel).
        /// The dark styles 41-48 start with #F9F9F9 instead of #616161 (verified for 2 series only).
        /// </summary>
        private static Color GetLegacyGreySeriesColor(bool isDarkStyle, int index, int count)
        {
            var grey = (isDarkStyle && index % 6 == 0) ? 0xF9 : LegacyGreys[index % 6];
            return ApplyLegacyRound(Color.FromArgb(255, grey, grey, grey), index, count);
        }

        /// <summary>
        /// Excel repeats the six base colors every six series. Each round is shaded or tinted, spread over count / 6 + 1 rounds:
        /// up to 5 series the base colors are used as they are, 6-11 series shade the first round 0.77 and tint the second 0.77,
        /// 12-17 series use shade 0.65, base, tint 0.65, and so on.
        /// </summary>
        private static Color ApplyLegacyRound(Color baseColor, int index, int count)
        {
            var rounds = count / 6 + 1;
            if (rounds <= 1)
            {
                return baseColor;
            }
            var round = index / 6;
            var variation = 0.7d * (2d * (round + 1) / (rounds + 1) - 1d);
            return ShadeTintLinear(baseColor, variation);
        }

        /// <summary>
        /// Negative values shade the color towards black, positive values tint it towards white. Calculated in linear light.
        /// </summary>
        private static Color ShadeTintLinear(Color color, double variation)
        {
            return Color.FromArgb(color.A, ShadeTintChannel(color.R, variation), ShadeTintChannel(color.G, variation), ShadeTintChannel(color.B, variation));
        }

        private static int ShadeTintChannel(int value, double variation)
        {
            var c = value / 255d;
            c = c <= 0.04045 ? c / 12.92 : Math.Pow((c + 0.055) / 1.055, 2.4);
            if (variation < 0)
            {
                c *= 1d + variation;
            }
            else
            {
                c = 1d - (1d - c) * (1d - variation);
            }
            c = c <= 0.0031308 ? c * 12.92 : 1.055 * Math.Pow(c, 1 / 2.4) - 0.055;
            return Math.Max(0, Math.Min(255, (int)Math.Round(c * 255d)));
        }

        /// <summary>
        /// Default line width in points of a line series legend key. Excel uses the series width, but at most 4pt.
        /// </summary>
        internal static double GetLegacyLegendLineWidth(int styleId)
        {
            return Math.Min(GetLegacyLineSeriesWidth(styleId), 4D);
        }

        internal static Color? GetStyleColorOrDefault(int styleId, Color col1, Color col2, Color col3, Color col4)
        {
            Color? themeColor = null;
            //Chart style can only be above 48 if it is Style102 which in this case should be equivalent with style2
            //Alternatively it's an unkown or unset style which should also default to style2
            styleId = styleId > (int)eChartStyle.Style48 ? (int)eChartStyle.Style2 : styleId;

            if (styleId == 0)
            {
                //Set to default instead for export
                //Otherwise epplus generated get weird.
                styleId = 2;
                //return Color.Empty;
            }

            if (styleId <= 32)
            {
                themeColor = col1;
            }
            else if (styleId <= 34)
            {
                themeColor = col2;
            }
            else if (styleId <= 40)
            {
                themeColor = col3;
            }
            else if (styleId <= 48)
            {
                themeColor = col4;
            }

            return themeColor;
        }

        /// <summary>
        /// 
        /// </summary>
        /// <param name="element"></param>
        /// <param name="ChartStyleId"></param>
        /// <param name="lineColor">The line color with fill styles etc applied</param>
        /// <returns></returns>
        /// <exception cref="InvalidOperationException"></exception>
        internal static ExcelThemeLine GetThemedLine(ExcelTheme theme, ChartElement element, int ChartStyleId, bool nodeIsEmpty, out Color? lineColor)
        {
            //Built-in chart styles after 2010 have essentially moved from 1->48 to 101->148
            if (ChartStyleId > 100 && ChartStyleId < 149)
            {
                ChartStyleId = ChartStyleId - 100;
            }
            //Chart style can only be above 48 if it is Style102 which in this case should be equivalent with style2
            //Alternatively it's an unkown or unset style which should also default to style2
            var styleId = ChartStyleId > (int)eChartStyle.Style48 ? (int)eChartStyle.Style2 : ChartStyleId;

            //Everything defaults to subtle style except Area and Floor at certain styles
            var AreaOrFloorOrOther = (ChartElement.ChartArea | ChartElement.Floor | ChartElement.OtherLines | ChartElement.MajorGridLines);
            if (AreaOrFloorOrOther.HasFlag(element))
            {
                var themedLine = theme.FormatScheme.BorderStyle[0];

                //When the node exists but is empty Excel does not apply default styles
                //It directly applies the themedLineColor
                if (nodeIsEmpty)
                {
                    //Is node empty inside the theme
                    if (themedLine.HasFill == false)
                    {
                        lineColor = Color.Transparent;
                        return themedLine;
                    }

                    bool isSchemeColor = themedLine.Fill.SolidFill.Color.ColorType == eDrawingColorType.Scheme && themedLine.Fill.SolidFill.Color.SchemeColor.Color == eSchemeColor.Style;

                    if (isSchemeColor)
                    {
                        lineColor = GetDefaultBorderColorForElement(theme, element, styleId);

                        if (themedLine.Fill.SolidFill.Color.Transforms.Count > 0 && lineColor.HasValue)
                        {
                            //var schemeClr = tc.ColorConverter.GetSchemeColor(ChartRenderer.Theme, eSchemeColor.Dark1);
                            //var tint = GetSchemeColorTint(eSchemeColor.Dark1, 0.45d);
                            lineColor = tc.ColorConverter.ApplyTransforms(lineColor.Value, themedLine.Fill.SolidFill.Color.Transforms);
                        }

                        return themedLine;
                    }
                    else
                    {
                        lineColor = themedLine.Fill.Color;
                    }
                    return themedLine;
                }

                lineColor = GetDefaultBorderColorForElement(theme, element, styleId);

                var themeColor = tc.ColorConverter.GetThemeColor(theme, themedLine.Fill.SolidFill.Color);
                if (themedLine.HasFill == false)
                {
                    //Node exists but has no fill. Excel considers this the same as transparent/noFill
                    lineColor = Color.Transparent;
                    return themedLine;
                }

                if (styleId < 41 || element == ChartElement.OtherLines || element == ChartElement.MajorGridLines)
                {
                    if (themedLine.Fill.SolidFill.Color.Transforms.Count > 0)
                    {
                        //themeColor = tc.ColorConverter.ApplyTintDrawing(themeColor.Value, 0.15d);
                        //but even in this case if there is no ln node found in style it appears to default to 75% despite a scheme color existing in the theme
                        lineColor = tc.ColorConverter.ApplyTransforms(lineColor.Value, themedLine.Fill.SolidFill.Color.Transforms);
                    }
                    else
                    {
                        //Default value Should arguably be 75% tint themeColor but something is strange...
                        //It appears closer to 50% in this specific case
                        //It also appears to be tx1 (black) and apply color and tint 0.25 in vba
                        var newTheme = tc.ColorConverter.ApplyTintDrawing(lineColor.Value, 0.25d);
                        lineColor = newTheme;
                    }
                }
                else
                {
                    //No Line
                    lineColor = Color.Transparent;
                    return null;
                }

                return themedLine;
            }
            else
            {
                throw new InvalidOperationException(
                    $"The enum option: '{Enum.GetName(typeof(ChartElement), element)}' is invalid. " +
                    $"Only ChartArea or Floor has a default themed line");
            }
        }

        /// <summary>
        /// 
        /// </summary>
        /// <param name="element"></param>
        /// <param name="ChartStyleId"></param>
        /// <param name="fillColor">The fill color with fill styles etc applied</param>
        /// <returns></returns>
        /// <exception cref="InvalidOperationException"></exception>
        protected ExcelDrawingFill GetThemedFill(ChartElement element, int ChartStyleId, out Color? fillColor)
        {
            //Built-in chart styles after 2010 have essentially moved from 1->48 to 101->148
            if (ChartStyleId > 100 && ChartStyleId < 149)
            {
                ChartStyleId = ChartStyleId - 100;
            }

            //Chart style can only be above 48 if it is Style102 which in this case should be equivalent with style2
            //Alternatively it's an unkown or unset style which should also default to style2
            var styleId = ChartStyleId > (int)eChartStyle.Style48 ? (int)eChartStyle.Style2 : ChartStyleId;

            var bg = ChartRenderer.Theme.FormatScheme.BackgroundFillStyle[0];

            if ((ChartElement.Floor | ChartElement.Walls).HasFlag(element))
            {
                fillColor = GetDefaultFillColorForElement(ChartRenderer.Theme, element, styleId);
                var themedFill = ChartRenderer.Theme.FormatScheme.BackgroundFillStyle[0];

                if (styleId > 32)
                {
                    if (themedFill.SolidFill.Color.Transforms.Count > 0)
                    {
                        fillColor = tc.ColorConverter.ApplyTransforms(fillColor.Value, themedFill.SolidFill.Color.Transforms);
                    }
                    else
                    {
                        //Hardcoded default for fills without any actual info in excel
                        var newTheme = tc.ColorConverter.ApplyTintDrawing(fillColor.Value, 0.75d);
                        fillColor = newTheme;
                    }
                }
                else
                {
                    //No Fill
                    fillColor = Color.Transparent;
                    return null;
                }

                return themedFill;
            }
            else
            {
                throw new InvalidOperationException(
                    $"The enum option: '{Enum.GetName(typeof(ChartElement), element)}' is invalid. " +
                    $"Only Walls or Floor has a default themed fill");
            }
        }

        /// <summary>
        /// If the first line style of the theme has color transforms, as in the Office 2007 - 2010 theme (shade and satMod).
        /// The Office 2013 and later themes have none.
        /// </summary>
        private static bool HasThemedLineTransforms(ExcelTheme theme)
        {
            var styles = theme?.FormatScheme?.BorderStyle;
            if (styles == null || styles.Count == 0) return false;
            var line = styles[0];
            return line.HasFill && line.Fill.SolidFill?.Color?.Transforms != null && line.Fill.SolidFill.Color.Transforms.Count > 0;
        }

        internal static Color? GetDefaultBorderColorForElement(ExcelTheme theme, ChartElement element, int ChartStyleId)
        {
            //Built-in chart styles after 2010 have essentially moved from 1->48 to 101->148
            if (ChartStyleId > 100 && ChartStyleId < 149)
            {
                ChartStyleId = ChartStyleId - 100;
            }
            //return Color.Empty;

            if ((ChartElement.Axis | ChartElement.MajorGridLines).HasFlag(element))
            {
                //No c:style and the legacy styles 1-40: Excel draws axis lines, tick marks and major gridlines in text 1 without tint
                //(black with the default theme). The chart area border keeps the 75% tint (#898989), see GetThemedLine.
                if (IsLegacyLightStyle(ChartStyleId))
                {
                    //The Office 2007 - 2010 theme has a shade on the first line style. With that theme Excel draws axis lines, tick marks and
                    //major gridlines in the same gray as the chart area border (#868686), not in text 1. Not verified for the dark styles 41-48.
                    if (GetLegacyStyleId(ChartStyleId) < 41 && HasThemedLineTransforms(theme))
                    {
                        GetThemedLine(theme, ChartElement.ChartArea, ChartStyleId, false, out Color? chartAreaLineColor);
                        if (chartAreaLineColor.HasValue) return chartAreaLineColor;
                    }
                    return GetSchemeColorTint(theme, eSchemeColor.Text1);
                }
                else
                {
                    return GetSchemeColorTint(theme, eSchemeColor.Dark1, 0.75d);
                }
            }
            else if (element.HasFlag(ChartElement.MinorGridLines))
            {
                var retCol = GetSchemeColorTint(theme, eSchemeColor.Text1, 0.5d);
                var retCol2and3 = GetSchemeColorTint(theme, eSchemeColor.Dark1, 0.5d);
                var retCol4 = GetSchemeColorTint(theme, eSchemeColor.Dark1, 0.9d);

                return GetStyleColorOrDefault(ChartStyleId, retCol, retCol2and3, retCol2and3, retCol4);
            }
            else if ((ChartElement.ChartArea | ChartElement.DataTable | ChartElement.Floor).HasFlag(element))
            {
                var retCol = GetSchemeColorTint(theme, eSchemeColor.Text1, 0.75d);
                var retCol2and3 = GetSchemeColorTint(theme, eSchemeColor.Dark1, 0.75d);
                var retCol4 = GetSchemeColorTint(theme, eSchemeColor.Text1, 1d);

                return GetStyleColorOrDefault(ChartStyleId, retCol, retCol2and3, retCol2and3, retCol4);
            }
            else
            {
                //Other lines should technically always be the enum here but keep it as Else just in case
                var retCol = GetSchemeColorTint(theme, eSchemeColor.Text1, 1d);
                var retCol2and3 = GetSchemeColorTint(theme, eSchemeColor.Dark1, 1d);
                var retCol4 = GetSchemeColorTint(theme, eSchemeColor.Text1, 1d);

                return GetStyleColorOrDefault(ChartStyleId, retCol, retCol2and3, retCol2and3, retCol4);
            }
        }


        private static Color? GetDefaultAccent(ExcelTheme theme, int ChartStyleId)
        {
            if (ChartStyleId < 35 || ChartStyleId > 40)
            {
                throw new InvalidOperationException($"Invalid ChartStyleId '{ChartStyleId}'" +
                    $"Default Accent tint must be between 35 and 40");
            }
            //35 == accent1, 36 == accent2 etc.
            var accentColor = (eSchemeColor.Accent1 + (ChartStyleId) - 35);
            return GetSchemeColorTint(theme, accentColor, 0.2d);
        }

        internal static Color? GetDefaultFillColorForElement(ExcelTheme theme, ChartElement element, int ChartStyleId)
        {
            //Built-in chart styles after 2010 have essentially moved from 1->48 to 101->148
            if(ChartStyleId > 100 && ChartStyleId < 149)
            {
                ChartStyleId = ChartStyleId - 100;
            }

            ChartStyleId = ChartStyleId > (int)eChartStyle.Style48 ? (int)eChartStyle.Style2 : ChartStyleId;

            if (element.HasFlag(ChartElement.ChartArea))
            {
                var retCol = GetSchemeColorTint(theme, eSchemeColor.Background1);
                var retCol2And3 = GetSchemeColorTint(theme, eSchemeColor.Light1);
                var retCol4 = GetSchemeColorTint(theme,eSchemeColor.Dark1);

                return GetStyleColorOrDefault(ChartStyleId, retCol, retCol2And3, retCol2And3, retCol4);
            }
            else if ((ChartElement.Floor | ChartElement.Walls | ChartElement.PlotArea2d).HasFlag(element))
            {
                var retCol = GetSchemeColorTint(theme, eSchemeColor.Background1);
                var retCol2 = GetSchemeColorTint(theme, eSchemeColor.Dark1, 0.2d);
                Color? retCol3 = Color.Empty;
                if (ChartStyleId > 34 && ChartStyleId < 41)
                {
                    retCol3 = GetDefaultAccent(theme, ChartStyleId);
                }
                var retCol4 = GetSchemeColorTint(theme, eSchemeColor.Dark1, 0.95d);

                return GetStyleColorOrDefault(ChartStyleId, retCol, retCol2, retCol3.Value, retCol4);
            }
            else
            {
                return null;
            }
        }

        protected Color GetEffectForChartElement(ChartElement element, int ChartStyleId)
        {
            throw new NotImplementedException("This method has not been implmented yet");
        }
        internal abstract Color? DefaultFillColor { get; }
        internal abstract Color? DefaultBorderColor { get; }
        abstract internal Color? GetDefaultFillColor();
        abstract internal Color? GetDefaultBorderColor();

    }
}
