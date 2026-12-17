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
using EPPlus.Export.ImageRenderer.RenderItems.Shared;
using EPPlus.Export.ImageRenderer.RenderItems.SvgItem;
using EPPlus.Export.Pdf.Helpers;
using EPPlus.Fonts.OpenType.Integration.DataHolders;
using EPPlus.Fonts.OpenType.Utils;
using EPPlus.Graphics;
using EPPlusImageRenderer.RenderItems;
using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart.Defaults;
using OfficeOpenXml.Drawing.Renderer.RenderItems.Textbox;
using OfficeOpenXml.Drawing.Renderer.TextBox;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Text;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Style;
using OfficeOpenXml.Utils.EnumUtils;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text;

namespace EPPlusImageRenderer.Svg
{
    internal class ChartTitleRenderer : ChartDrawingObjectWithBackground
    {
        ExcelChartTitleStandard _title;
        string _titleText;
        ChartRenderer _svgChart;
        /// <summary>
        /// If the title belongs to a vertical axis. Excel rotates these titles -90 degrees when the text body has no rotation.
        /// </summary>
        bool _isVerticalAxisTitle;
        /// <summary>
        /// If the title is drawn over the plot area.
        /// </summary>
        internal bool Overlay
        {
            get
            {
                return _title.Overlay;
            }
        }

        /// <summary>
        /// 
        /// </summary>
        /// <param name="sc"></param>
        /// <param name="t"></param>
        /// <param name="defaultText"></param>
        /// <param name="axis">If null, this is the main chart title.</param>
        /// <param name="isDisplayUnitTitle">If the tile is the display unit title</param>
        internal ChartTitleRenderer(ChartRenderer sc, ExcelChartTitleStandard t, string defaultText, ChartAxisRenderer axis=null, bool isDisplayUnitTitle=false) : base(sc)
        {
            _svgChart = sc;
            _isVerticalAxisTitle = axis != null && axis.Axis.IsVertical;

            //These are hard coded margins for the title box.
            LeftMargin = RightMargin = 3; //4px
            TopMargin = BottomMargin = 1.5; //2px
            LeftMargin = RightMargin = 3; //4px
            TopMargin = BottomMargin = 1.5; //2px

            var maxWidth = sc.Bounds.Width * 0.8;
            var maxHeight = sc.Bounds.Height / 2D;
            _title = t;
            if (axis==null)
            {
                _titleText = GetDefaultChartTitleText(sc, t, defaultText);
            }
            else
            {
                if (string.IsNullOrEmpty(t.DisplayedText) == false)
                {
                    _titleText = t.DisplayedText;
                }
                else
                {
                    _titleText = t.Font.GetCapitalizedText(defaultText);
                }
            }

            if (t.Layout.HasLayout) //Only for the main chart title, axis titles don't support manual layout in Excel.
            {

                InitTextBox(maxWidth, maxHeight, DefaultFonts2007Style.Title);
                var mr = GetRectFromManualLayout(sc, t.Layout);
                TextBox.Top = mr.Top;
                TextBox.Left = mr.Left;
            }
            else
            {
                if (axis == null)
                {
                    InitTextBox(maxWidth, maxHeight, DefaultFonts2007Style.Title);
                    if (TextBox.Rotation != 0)
                    {
                        //A rotated chart title turns in place around its centre, and is placed by the turned box,
                        //so it stays centred below the top edge instead of swinging around its top-left corner.
                        TextBox.InnerRotationAnchor = RotationAnchor.Middle;
                        TextBox.InnerRotation = TextBox.Rotation;
                        TextBox.Rotation = 0;
                        TextBox.AlignLeftWithXPos();
                        TextBox.AlignTopWithYPos();
                    }
                    TextBox.Top = (float)6;                                       //6 point for the chart title standard offset.
                    TextBox.Left = (float)(sc.Bounds.Width - TextBox.Width) / 2;
                }
                else
                {
                    var isVertical = axis.Axis.IsVertical;
                    maxWidth = sc.Bounds.Width * (isVertical ? 0.2 : 0.8);   //Max Width.
                    maxHeight = sc.Bounds.Height * (isVertical ? 0.8 : 0.2); //Max Height.

                    InitTextBox(maxWidth, maxHeight, DefaultFonts2007Style.AxisTitle);
                    if(isDisplayUnitTitle)
                    {
                        SetAxisTitleRect(sc, axis, true);
                    }
                    else
                    {
                        SetAxisTitleRect(sc, axis, false);
                    }
                }
            }
            //Default NoFill for title and axis titles if not set
            Rectangle.Style.SetDrawingPropertiesFill(sc.Theme, t.Fill, sc.Chart.StyleManager.Style?.Title.FillReference.Color, UserSpaceSettings.ObjectBoundingBox, Color.Transparent);
            Rectangle.Style.SetDrawingPropertiesBorder(sc.Theme, t.Border, sc.Chart.StyleManager.Style?.Title.BorderReference.Color, t.Border.Fill.Style != eFillStyle.NoFill, () => Color.Transparent, 0.75);
        }

        private void SetAxisTitleRect(ChartRenderer sc, ChartAxisRenderer axis, bool isDisplayUnitTitle)
        {
            var margin = 8F;
            switch (axis.Axis.AxisPosition)
            {
                case eAxisPosition.Left:
                    TextBox.Top = sc.GetPlotAreaTop();
                    if (isDisplayUnitTitle)
                    {
                        var titleWidth = (axis.Title?.Rectangle.Width??0D);
                        TextBox.Left = sc.Chart.HasLegend && sc.Chart.Legend.Position == eLegendPosition.Left ? sc.Legend.Rectangle.Right + LeftMargin + titleWidth : titleWidth + margin;
                    }
                    else
                    {
                        TextBox.Left = sc.Chart.HasLegend && sc.Chart.Legend.Position == eLegendPosition.Left ? sc.Legend.Rectangle.Right + LeftMargin : margin;
                    }
                    break;
                case eAxisPosition.Right:
                    TextBox.Top = sc.GetPlotAreaTop();
                    TextBox.Left = sc.Chart.HasLegend && sc.Chart.Legend.Position == eLegendPosition.Right || sc.Chart.Legend.Position == eLegendPosition.TopRight ? sc.Legend.Rectangle.Left - Rectangle.Width - margin : sc.Bounds.Right - Rectangle.Width - margin;
                    break;
                case eAxisPosition.Bottom:
                    TextBox.Top = sc.ChartArea.Rectangle.Height - margin - Rectangle.Height;
                    TextBox.Left = GetHorizontalLeft(sc);
                    break;
                case eAxisPosition.Top:
                    TextBox.Top = sc.Title != null && sc.Title._title.Layout.HasLayout==false ? sc.Title.TextBox.Height+margin : margin;
                    TextBox.Left = GetHorizontalLeft(sc);
                    break;
                //case eActualAxisPosition.BottomSecond:
                //    Rectangle.Top = sc.HorizontalAxis.Rectangle.Bottom;
                //    Rectangle.Left = GetHorizontalLeft(sc);
                //    break;
                //case eActualAxisPosition.RightSecond:
                //    Rectangle.Top = sc.GetPlotAreaTop();
                //    Rectangle.Left = sc.VerticalAxis.Rectangle.Right;
                //    break;
            }
        }

        private double GetHorizontalLeft(ChartRenderer sc)
        {
            var margin = 8F;
            if (sc.HorizontalAxis!=null)
            {
                if(sc.HorizontalAxis.Axis.Deleted && sc.HorizontalAxis.Title != null && sc.HorizontalAxis.Title._title.Layout.HasLayout==false)
                {
                    return sc.HorizontalAxis.Title.Rectangle.Right;
                }
                return sc.HorizontalAxis.Rectangle.Right;
            }
            else
            {
                return margin;
            }
        }

        private static string GetDefaultChartTitleText(ChartRenderer sc, ExcelChartTitleStandard t, string defaultText)
        {
            if (string.IsNullOrEmpty(t.DisplayedText) == false)
            {
                defaultText = t.DisplayedText;
            }
            else if (sc.Chart.PlotArea.ChartTypes.Count == 1 && sc.Chart.Series.Count == 1)
            {
                if (string.IsNullOrEmpty(sc.Chart.Series[0].Header))
                {
                    var s = sc.Chart.Series[0];
                    if (s.NumberLiteralsX != null && s.NumberLiteralsX.Length > 0)
                    {
                        defaultText = s.NumberLiteralsX[0].ToString(CultureInfo.InvariantCulture);
                    }
                    else if (s.StringLiteralsX != null && s.StringLiteralsX.Length > 0)
                    {
                        defaultText = s.StringLiteralsX[0];
                    }
                    else if(s.HeaderAddress!=null)
                    {
                        defaultText = s.GetHeaderText(0);
                    }
                }
                else
                {
                    defaultText = sc.Chart.Series[0].Header;
                }
            }

            return defaultText;
        }

        internal void InitTextBox(double maxWidth, double maxHeight, MeasurementFont defaultFont)
        {
            TextBox = new DrawingTextContainer(ChartRenderer.RenderContext, _svgChart.Drawing, _svgChart.ChartArea.Rectangle, defaultFont, maxWidth, maxHeight);
            TextBox.HasBackground = true;
            TextBox.TextBody.Style.FillColor = "#" + ChartRenderer.InbuiltStyleFontColor.Value.ToColorString();

            TextBox.TextBody.GroupDefaultFont = new RichTextFormatDrawing()
            {
                Bold = defaultFont.Style.HasFlag(MeasurementFontStyles.Bold),
                Italic = defaultFont.Style.HasFlag(MeasurementFontStyles.Italic),
                UnderlineType = defaultFont.Style.HasFlag(MeasurementFontStyles.Underline) == true ? eDrawingUnderLineType.Dash : eDrawingUnderLineType.None,
                StrikeType = defaultFont.Style.HasFlag(MeasurementFontStyles.Strikeout) == true ? eDrawingStrikeType.Single : eDrawingStrikeType.No,
                Size = defaultFont.Size,
                //The text body's default font is resolved and substituted for the render target.
                Family = TextBox.GetTextBody()._defaultFont.FontFamily,
            };

            if (_title.TextBody.Rotation.HasValue && _title.TextBody.Rotation != 0)
            {
                TextBox.Rotation = _title.TextBody.Rotation.Value;
            }
            else if (_title.TextBody.VerticalText == eTextVerticalType.Vertical270)
            {
                //Vertical text is drawn as text rotated a quarter, vert270 counterclockwise.
                TextBox.Rotation = -90;
            }
            else if (_title.TextBody.VerticalText == eTextVerticalType.Vertical ||
                     _title.TextBody.VerticalText == eTextVerticalType.EastAsianVertical ||
                     _title.TextBody.VerticalText == eTextVerticalType.MongolianVertical)
            {
                TextBox.Rotation = 90;
            }
            else if(_title.Rotation != 0)
            {
                TextBox.Rotation = _title.Rotation;
            }
            else if (_isVerticalAxisTitle && _title.TextBody.HasNoRotationOrVerticalText)
            {
                //Excel's default for a vertical axis title without a rot attribute is text rotated a quarter counterclockwise (rot="-5400000").
                TextBox.Rotation = -90;
            }
            if (_title.TextBody.Paragraphs.Count > 0)
            {
                if (_title.TextBody.Paragraphs[0].DefaultRunProperties.Bold == false)
                {
                    //If default settings have it set to Not Bold set default setting to Not Bold
                    TextBox.TextBody.GroupDefaultFont.Bold = false;
                }

                TextBox.ImportTextBodyAndParagraphs(_title.TextBody, true, ExcelHorizontalAlignment.Center);
            }
            else
            {
                var p = _title.DefaultTextBody.Paragraphs.FirstOrDefault();                
                if(p==null)
                {
                    //Default font size for an item within a drawing is 10pt if unspecified. The font is the theme's minor (body) font.
                    var rtItem = new RichTextFormatSimple(_titleText, ChartRenderer.Theme.GetFontByCode("+mn-lt"), 10f);
                    rtItem.Bold = _title.DefaultTextBody.Paragraphs.FirstDefaultRunProperties.Bold;
                    rtItem.Size = _title.DefaultTextBody.Paragraphs.FirstDefaultRunProperties.Size;
                    rtItem.FontColor = Color.Black;
                    TextBox.TextBody.AddParagraph(rtItem);
                    TextBox.TextBody.Paragraphs[0].HorizontalAlignment = TextAlignment.Center;
                   //if(TextBox.TextBody.GroupDefaultFont == null)
                   //{
                   //    TextBox.TextBody.GroupDefaultFont = new RichTextFormatDrawing();
                   //    TextBox.TextBody.GroupDefaultFont.Bold = _title.DefaultTextBody.Paragraphs.FirstDefaultRunProperties.Bold;
                   //    TextBox.TextBody.GroupDefaultFont.Size = _title.DefaultTextBody.Paragraphs.FirstDefaultRunProperties.Size;
                   //}
                   //TextBox.AddText(_titleText);
                   //TextBox.TextBody.Paragraphs.Last().DefaultParagraphFont = new RichTextFormatDrawing() { Bold = _title.DefaultTextBody.Paragraphs.FirstDefaultRunProperties.Bold, Size = _title.DefaultTextBody.Paragraphs.FirstDefaultRunProperties.Size};
                   TextBox.TextBody.RecalculateParagraphs();
                }
                else
                {
                    if(p.DefaultRunProperties.Bold == false)
                    {
                        //If default settings have it set to Not Bold set default setting to Not Bold
                        TextBox.TextBody.GroupDefaultFont.Bold = false;
                    }

                    TextBox.ImportParagraph(p, 0, _titleText);
                }
            }

            TextBox.LeftMargin = LeftMargin;
            TextBox.RightMargin = RightMargin;
            TextBox.TopMargin = TopMargin;
            TextBox.BottomMargin = BottomMargin;
            TextBox.TextBody.VerticalAlignment = TextAnchoringType.Top;
        }

        public DrawingTextContainer TextBox
        {
            get; private set;
        }
        internal override RectRenderItem Rectangle { get => TextBox.Rectangle; set => base.Rectangle = value; }

        /// <summary>
        /// Titles have no fill unless one is set on the title or in the chart style.
        /// </summary>
        internal override Color? DefaultFillColor => Color.Transparent;

        internal override Color? DefaultBorderColor => null;

        public override void AppendRenderItems(List<Transform> renderItems)
        {
            TextBox.Name = $"{Chart.Name}_Title_Rect";
            var p = _title.DefaultTextBody.Paragraphs.FirstOrDefault();
            if (p != null)
            {
                TextBox.TextBody.FontColorString = "#" + p.DefaultRunProperties.Fill.Color.ToColorString();

                TextBox.Rectangle.Style.SetDrawingPropertiesFill(_svgChart.Theme, _title.Fill, _svgChart.Chart.StyleManager.Style?.Title.FillReference.Color, UserSpaceSettings.ObjectBoundingBox, DefaultFillColor);
                //Default is actually NoLine
                TextBox.Rectangle.Style.SetDrawingPropertiesBorder(_svgChart.Theme, _title.Border, _svgChart.Chart.StyleManager.Style?.Title.BorderReference.Color, _title.Border.Fill.Style != eFillStyle.NoFill, () => DefaultBorderColor, 0.75);
            }
            renderItems.Add(TextBox);
        }

        internal override Color? GetDefaultFillColor()
        {
            return DefaultFillColor;
        }

        internal override Color? GetDefaultBorderColor()
        {
            return DefaultBorderColor;
        }

        internal double GetBottomOverlay(double overlayValue=0)
        {
            if(Overlay)
            {
                return overlayValue;
            }
            else
            {
                var lastLine = TextBox?.TextBody?.Paragraphs?.Last().Lines?.Last();
                if(lastLine != null)
                {
                    
                    //Excel spaces the bottom one line lower than the rect
                    var lineSpace = lastLine.LargestDescent*2d;
                    //The container's bottom: the title's bottom also when its text is turned (InnerRotation).
                    return TextBox.GlobalBottom + lineSpace;
                }
                else
                {
                    return TextBox.GlobalBottom;
                }
            }
        }

        internal double GetHeightOverlay(double overlayValue=0)
        {
            if (Overlay)
            {
                return overlayValue;
            }
            else
            {
                return TextBox?.RotatedHeight ?? overlayValue;                
            }
        }
    }
}