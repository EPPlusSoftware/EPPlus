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
        RichTextFormatDrawing ShapeDefaultFont;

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
                if (ChartStyleId == (int)eChartStyle.None)
                {
                    //No c:style element: Excel draws axis lines, tick marks and gridlines in text 1 without tint (black with the default theme).
                    //Only the chart area border keeps the 75% tint (#898989), see GetThemedLine.
                    return GetSchemeColorTint(theme, eSchemeColor.Text1);
                }
                //There's only really two options in this particular case
                if (ChartStyleId <= 32)
                {
                    return GetSchemeColorTint(theme, eSchemeColor.Text1, 0.75d);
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
