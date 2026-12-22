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
using EPPlus.Export.ImageRenderer.Svg.Chart;
using EPPlus.Export.Utils;
using EPPlus.Fonts.OpenType.Integration;
using EPPlus.Fonts.OpenType.Integration.DataHolders;
using EPPlus.Graphics;
using EPPlusImageRenderer.RenderItems;
using OfficeOpenXml.Core;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart;
using OfficeOpenXml.Drawing.Renderer.TextBox;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Statistical;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Text;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.Style;
using OfficeOpenXml.Utils.EnumUtils;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Linq;
namespace EPPlusImageRenderer.Svg
{
    internal interface ILegendKeyContainer
    {
        float MarginItemsWidth { get; }
        double MaxWidth { get; }
        double MaxHeight { get; }
        List<TextMeasurement> SeriesHeadersMeasure { get; }
        List<DrawingLegendSerie> SeriesIcon { get; }
        eLegendPosition Position { get; }
        EPPlusReadOnlyList<ExcelChartLegendEntry> Entries { get; }
        ExcelTextBody TextBody { get; }
    }
    internal class ChartLegendRenderer : ChartDrawingObjectWithBackground, ILegendKeyContainer
    {
        
        List<TextMeasurement> _seriesHeadersMeasure = new List<TextMeasurement>();
        ITextMeasurer _ttMeasurer;
        const float MarginIconText = 1.5f;
        const float MarginHeight = 7.5f;
        const float LineLength = 21;
        const float MinBarLength = 4;
        float MinPieLength = 5.25f;
        float _marginItemsWidth;
        double _maxWidth, _maxHeight;
        double _legendFontSize = 10;

        //A left or right legend, calibrated against Excel with the LegendGap and LongNames workbooks (Calibri 10pt). All values in points.
        /// <summary>The gap between the right edge of the plot area and the legend keys, when the legend is on the right.
        /// Half the last label of a horizontal value axis is added to it (see ChartAxisRenderer.GetLastLabelOverhang).</summary>
        internal const double PlotAreaToKeyGap = 16.125;
        /// <summary>The distance from the end of the widest legend text to the right edge of the chart.</summary>
        const double TextToChartEdge = 10;
        /// <summary>The size of a square legend key, as a factor of the font size (5.45pt for 10pt text).</summary>
        const double KeySizeFactor = 0.545;
        /// <summary>The distance from the left edge of the key to the start of the text, as a factor of the font size (7.84pt for 10pt text).</summary>
        const double KeyToTextFactor = 0.784;
        /// <summary>The space between two entries, added to the height of the text. Close to <see cref="HorizontalGridRowSpacing"/>.</summary>
        const double VerticalEntrySpacing = 5.9;
        /// <summary>The largest width of the legend, from the left edge of the keys to the chart edge, as a factor of the chart width.
        /// Longer text wraps at word boundaries. Where Excel broke the lines in the LongNames workbook (charts 400 and 600 pixels wide)
        /// puts the factor between 34.5% and 35.3%.</summary>
        const double VerticalMaxWidthFactor = 0.349;
        internal ChartLegendRenderer(ChartRenderer sc) : base(sc)
        {

            var mf = Chart.Font.GetMeasureFont(DefaultFonts2007Style.Legend);
            // Through the render context, so the family is substituted for the target and resolved
            // with the context's resolution mode, as the legend text itself is.
            var shaper = RenderContext.GetMeasurementShaper(new FontFormatBase(mf));
            var _ttMeasurer = new OpenTypeFontTextMeasurer(shaper);

            if (sc.Chart.HasLegend == false && sc.Chart.Series.Count == 0)
            {
                return;
            }

            var l = ((ExcelChartStandard)sc.Chart).Legend;
            _legendFontSize = l.Font.GetMeasureFont(DefaultFonts2007Style.Legend).Size;
            IsExcelVerticalLayout = (l.Position == eLegendPosition.Left || l.Position == eLegendPosition.Right || l.Position == eLegendPosition.TopRight) &&
                                    l.Layout.HasLayout == false &&
                                    sc.Chart.PlotArea.ChartTypes.Any(x => x.IsTypePieDoughnut()) == false;

            LeftMargin = RightMargin = 3; //4px
            TopMargin = BottomMargin = 3; //4px
            _marginItemsWidth = mf.Size / 2; //We use half the size of the font as margin between items.

            switch (l.Position)
            {
                case eLegendPosition.Top:
                case eLegendPosition.Bottom:
                    if(sc.Chart.IsTypePie())
                    {
                        _maxWidth = sc.ChartArea.Rectangle.Width * 0.95d;
                    }
                    else
                    {
                        _maxWidth = sc.ChartArea.Rectangle.Width * 0.85d;
                    }
                    _maxHeight = sc.ChartArea.Rectangle.Height * 0.6d;
                    break;
                default:
                    _maxWidth = sc.ChartArea.Rectangle.Width * 0.27d;
                    _maxHeight = sc.ChartArea.Rectangle.Height * 0.85d;
                    break;
            }
            double entryWidth, entryHeight;

            Rectangle = GetLegendRectangleAndEntrySize(l, out entryWidth, out entryHeight);
            LayoutRectangle = Rectangle;

            if (l.Layout.HasLayout) //Manual layout will override the position and size of legend, but not the entry size which is used for calculating the position of legend entries.
            {
                Rectangle = GetRectFromManualLayout(sc, l.Layout);
            }

            Rectangle.Style.SetDrawingPropertiesFill(sc.Theme, l.Fill, sc.Chart.StyleManager.Style?.Title.FillReference.Color, UserSpaceSettings.UserSpaceOnUse_Global, DefaultFillColor);
            Rectangle.Style.SetDrawingPropertiesBorder(sc.Theme, l.Border, sc.Chart.StyleManager.Style?.Legend.BorderReference.Color, l.Border.Fill.Style != eFillStyle.NoFill, () => DefaultBorderColor, 0.75);
            
            var pSls = SetLegendSeries(entryWidth, entryHeight);
            SetLegendTrendlines(entryWidth, entryHeight, pSls);
            if (l.Layout.HasLayout == false)
            {
                LayoutVerticalLegend();
                RemoveOverflowingEntries();
                FitHorizontalLegend(entryHeight);
            }
            else
            {
                LayoutManualLegend();
            }
        }

        /// <summary>
        /// Entries in a top or bottom legend are as wide as their own key and text,
        /// so the legend is resized to the entries and centered again.
        /// Pie legends are laid out by <see cref="LegendIconRenderer.SetPieLegend"/>.
        /// </summary>
        /// <summary>
        /// A legend with a manual layout has a fixed size. Excel fills it like a grid from the top left:
        /// as many entries per row as fit the width, all columns equally wide, and the rows spread evenly over the height
        /// with each entry centered vertically in its row.
        /// </summary>
        private void LayoutManualLegend()
        {
            var entries = SeriesIcon.Where(x => x != null && (x.SeriesIcon != null || x.Textbox != null)).ToList();
            if (entries.Count == 0) return;

            var widest = 0D;
            foreach (var e in entries)
            {
                e.GetEntryBounds(out double left, out _, out double right, out _);
                widest = Math.Max(widest, right - left);
            }
            if (widest <= 0) return;

            var width = Rectangle.Width;
            var height = Rectangle.Height;
            var available = width - LeftMargin - RightMargin;
            var cols = (int)Math.Floor((available + MarginItemsWidth) / (widest + MarginItemsWidth));
            cols = Math.Max(1, Math.Min(cols, entries.Count));
            var rows = (int)Math.Ceiling(entries.Count / (double)cols);
            var colWidth = width / cols;
            var rowHeight = height / rows;

            for (int i = 0; i < entries.Count; i++)
            {
                var e = entries[i];
                e.GetEntryBounds(out double left, out double top, out _, out double bottom);
                var col = i % cols;
                var row = i / cols;
                e.OffsetX = col * colWidth + LeftMargin - left;
                e.OffsetY = (row + 0.5) * rowHeight - (top + bottom) / 2;
            }
        }

        /// <summary>
        /// A left or right legend is limited in height. Like Excel, entries that do not fit within the legend are not shown.
        /// </summary>
        private void RemoveOverflowingEntries()
        {
            if (Position != eLegendPosition.Left && Position != eLegendPosition.Right && Position != eLegendPosition.TopRight) return;

            var maxBottom = Rectangle.Height - BottomMargin;
            var removed = false;
            for (int i = SeriesIcon.Count - 1; i >= 0; i--)
            {
                var e = SeriesIcon[i];
                if (e == null || (e.SeriesIcon == null && e.Textbox == null)) continue;
                e.GetEntryBounds(out _, out _, out _, out double bottom);
                if (bottom + e.OffsetY > maxBottom + 0.01)
                {
                    SeriesIcon.RemoveAt(i);
                    removed = true;
                }
            }

            if (removed && IsExcelVerticalLayout)
            {
                //The legend shrinks to the entries that are left.
                var lastBottom = SeriesIcon.Where(x => x != null && (x.SeriesIcon != null || x.Textbox != null))
                                           .Select(x => { x.GetEntryBounds(out _, out _, out _, out double b); return b + x.OffsetY; })
                                           .DefaultIfEmpty(TopMargin).Max();
                Rectangle.Height = lastBottom + BottomMargin;
            }
        }

        /// <summary>
        /// A left or right legend laid out as Excel does (see the constants above):
        /// every entry gets a row as high as the highest entry, so text that wraps to several lines makes all rows higher,
        /// and the text is at the top of its row,
        /// the keys are squares that scale with the font, the legend is as wide as its widest text,
        /// and a right legend ends a fixed distance from the chart edge. The legend is centered vertically in <see cref="ChartPlotareaRenderer"/>.
        /// Line keys keep their length and position.
        /// </summary>
        private void LayoutVerticalLegend()
        {
            if (IsExcelVerticalLayout == false) return;
            var entries = SeriesIcon.Where(x => x != null && (x.SeriesIcon != null || x.Textbox != null)).ToList();
            if (entries.Count == 0) return;

            var keySize = _legendFontSize * KeySizeFactor;
            var right = 0D;
            var rowHeight = 0D;
            foreach (var e in entries)
            {
                if (e.SeriesIcon is RectRenderItem key && e.Textbox != null)
                {
                    //The key is centered on the first line of the text.
                    var center = key.Top + key.Height / 2;
                    key.Width = keySize;
                    key.Height = keySize;
                    key.Top = center - keySize / 2;
                    e.Textbox.Left = key.Left + GetKeyToText();
                }
                e.GetEntryBounds(out _, out double entryTop, out double entryRight, out double entryBottom);
                rowHeight = Math.Max(rowHeight, entryBottom - entryTop);
                right = Math.Max(right, entryRight);
            }

            //Excel gives all entries the same row height: a wrapped name of three lines makes every row three lines high (LongNames workbook, charts 4 and 5).
            var top = TopMargin;
            foreach (var e in entries)
            {
                e.GetEntryBounds(out _, out double entryTop, out _, out _);
                e.OffsetY = top - entryTop;
                top += rowHeight + VerticalEntrySpacing;
            }

            Rectangle.Width = right + RightMargin;
            Rectangle.Height = Math.Min(top - VerticalEntrySpacing + BottomMargin, _maxHeight);
            if (Position == eLegendPosition.Right || Position == eLegendPosition.TopRight)
            {
                Rectangle.Left = ChartRenderer.ChartArea.Rectangle.Width - TextToChartEdge - right;
            }
        }

        private double GetKeyToText()
        {
            return _legendFontSize * KeyToTextFactor;
        }

        /// <summary>
        /// The space between the columns of a top or bottom legend that wraps to several rows. Calibrated against Excel.
        /// </summary>
        const double HorizontalGridColumnSpacing = 1.75;
        /// <summary>
        /// The space between the rows of a top or bottom legend that wraps to several rows, added to the line height.
        /// Calibrated against Excel: about 5.8pt for both 9pt, 10pt and 14pt legend text.
        /// </summary>
        const double HorizontalGridRowSpacing = 5.8;
        /// <summary>
        /// When the entries of a top or bottom legend do not fit in one row, Excel places them in a grid:
        /// all columns are as wide as the widest entry, and the entries are spread evenly over the rows
        /// (8 entries that need 2 rows get 4 columns). The legend is resized to the grid and centered.
        /// </summary>
        private void LayoutHorizontalLegendGrid(double entryHeight)
        {
            var entries = SeriesIcon.Where(x => x != null && (x.SeriesIcon != null || x.Textbox != null)).ToList();
            if (entries.Count == 0) return;

            var widest = 0D;
            var firstTop = double.MaxValue;
            foreach (var e in entries)
            {
                e.GetEntryBounds(out double left, out double top, out double right, out _);
                widest = Math.Max(widest, right - left);
                firstTop = Math.Min(firstTop, top);
            }
            if (widest <= 0) return;

            var available = MaxWidth - LeftMargin - RightMargin;
            var maxCols = (int)Math.Floor((available + HorizontalGridColumnSpacing) / (widest + HorizontalGridColumnSpacing));
            maxCols = Math.Max(1, Math.Min(maxCols, entries.Count));
            var rows = (int)Math.Ceiling(entries.Count / (double)maxCols);
            var cols = (int)Math.Ceiling(entries.Count / (double)rows);
            var rowStep = entryHeight + HorizontalGridRowSpacing;

            for (int i = 0; i < entries.Count; i++)
            {
                var e = entries[i];
                e.GetEntryBounds(out double left, out double top, out _, out _);
                var col = i % cols;
                var row = i / cols;
                e.OffsetX = LeftMargin + col * (widest + HorizontalGridColumnSpacing) - left;
                e.OffsetY = firstTop + row * rowStep - top;
            }

            Rectangle.Width = LeftMargin + cols * widest + (cols - 1) * HorizontalGridColumnSpacing + RightMargin;
            Rectangle.Left = (ChartRenderer.ChartArea.Rectangle.Width - Rectangle.Width) / 2;
            Rectangle.Height = TopMargin + entryHeight + (rows - 1) * rowStep + BottomMargin;
            if (Position == eLegendPosition.Bottom)
            {
                Rectangle.Top = ChartRenderer.ChartArea.Rectangle.Height - Rectangle.Height - BottomMargin - TopMargin;
            }
        }

        private void FitHorizontalLegend(double entryHeight)
        {
            if ((Position != eLegendPosition.Top && Position != eLegendPosition.Bottom) ||
                SeriesIcon.Count == 0 ||
                Chart.PlotArea.ChartTypes.Any(x => x.IsTypePieDoughnut()))
            {
                return;
            }

            var textRows = SeriesIcon.Where(x => x.Textbox != null).Select(x => Math.Round(x.Textbox.Top, 2)).Distinct().Count();
            if (textRows > 1)
            {
                LayoutHorizontalLegendGrid(entryHeight);
                return;
            }

            var right = SeriesIcon.Where(x => x.Textbox != null).Select(x => x.TextRight).DefaultIfEmpty(0D).Max();
            if (right <= 0) return;
            Rectangle.Width = right + RightMargin;
            Rectangle.Left = (ChartRenderer.ChartArea.Rectangle.Width - Rectangle.Width) / 2;

            var rows = SeriesIcon.Where(x => x.Textbox != null).Select(x => Math.Round(x.Textbox.Top, 2)).Distinct().Count();
            if (rows > 1 || Rectangle.Height > entryHeight * 1.5 + 0.01)
            {
                Rectangle.Height = TopMargin + entryHeight + (rows - 1) * entryHeight * 1.25 + BottomMargin;
                if (Position == eLegendPosition.Bottom)
                {
                    Rectangle.Top = ChartRenderer.ChartArea.Rectangle.Height - Rectangle.Height - BottomMargin - TopMargin;
                }
            }
        }

        private RectRenderItem GetLegendRectangleAndEntrySize(ExcelChartLegend l, out double entryWidth, out double entryHeight)
        {
            //var rect = new RectRenderItem(RectanBounds);
            var rect = Rectangle = new RectRenderItem(ChartRenderer.Bounds);
            var widest = 0d;
            var highest = 0d;
            var index = 0;
            var deletedEntries = 0;
            //Find the widest and hightest legend entry, and calculate the total width and hight of the legend based on the orientation. 
            foreach (var ct in Chart.PlotArea.ChartTypes)
            {
                if (ct.GetType() == typeof(ExcelPieChart))
                {
                    //Pie chart cares only about first series
                    if (ct.Series.Count > 0 && ct.Series[0].GetType() == typeof(ExcelPieChartSerie))
                    {
                        var ps = (ExcelPieChartSerie)ct.Series[0];
                        var catValues = DrawingExtensions.LoadSeriesValues(ct, ps.XSeries, ps.NumberLiteralsX, ps.StringLiteralsX);

                        //Excel fallsback to index + 1 if no literals and no series 
                        if (catValues == null)
                        {
                            catValues = new List<Object>();
                            foreach (var dp in ps.DataPoints)
                            {
                                catValues.Add($"{dp.Index + 1}");
                            }
                        }
                        for (int i = 0; i < catValues.Count; i++)
                        {
                            var entry = Entries?.FirstOrDefault(x => x.Index == index);
                            if (entry != null && entry.Deleted == true)
                            {
                                index++;
                                deletedEntries++;
                                continue;
                            }
                            var text = catValues[i].ToString();
                            GetSerieSize(l, index, text, ref widest, ref highest);
                            index++;
                        }
                        Chart.Legend.TextBody.GetInsetsOrDefaults(out double lDefMargin, out double tDefMarg, out double rDefMargin, out double bDefMarg);

                        //In Excel VBA the margins for legend.TextFrame2 appear to always be 7.2:
                        //RightMargin = rDefMargin;
                        LeftMargin = lDefMargin;

                        //widest += rDefMargin;

                        //if (MinPieLength < highest * 0.5d)
                        //{
                        //    MinPieLength = (float)(highest * 0.5d);
                        //}
                    }
                    //Skip the rest
                    break;
                }
                //Single series bar/column chart, the legend entries are the categories, not the series. //J
                //---
                //That's not true if Both Series and XSeries exists on e.g a clustered column chart.
                //Uncertain of what scenario this is helpful for. Most bar and column charts don't appear to work this way even with a single series
                //It IS the correct way for Pie charts and for a series with only a single point in it and no xSSeries so perhaps that?
                //See EpplusTest.Export.SvgExport tests especially DtPt tests. //O
                else if (IsLegendPerPoint())
                {
                    var s = ct.Series[0];
                    var catSeries = s.XSeries;

                    var catValues = DrawingExtensions.LoadSeriesValues(ct, catSeries, s.NumberLiteralsX, s.StringLiteralsX);
                    var valValues = DrawingExtensions.LoadSeriesValues(ct, s.Series, s.NumberLiteralsY, s.StringLiteralsY);

                    //If there is no xSeries but there ARE SerieValues we MUST use the serie values
                    //Same vice-versa
                    if (catValues == null)
                    {
                        if(valValues != null)
                        {
                            catValues = valValues;
                        }
                    }

                    if(catValues != null)
                    {
                        for (int i = 0; i < catValues.Count; i++)
                        {
                            var text = catValues[i].ToString();
                            GetSerieSize(l, index, text, ref widest, ref highest);
                            index++;
                        }
                    }
                }
                else
                {
                    foreach (var s in ct.Series)
                    {
                        var entry = Entries?.FirstOrDefault(x => x.Index == index);
                        if (entry != null && entry.Deleted == true)
                        {
                            index++;
                            deletedEntries++;
                            _seriesHeadersMeasure.Add(default); //Deleted entry, add 0 to keep the collection the same as the series.
                            continue;
                        }
                        var text = s.GetHeaderText(index);
                        GetSerieSize(l, index, text, ref widest, ref highest);

                        if(highest == 0)
                        {
                            highest = MinBarLength;
                        }
                        if(widest == 0)
                        {
                            widest = MinBarLength;
                        }

                        index++;
                    }
                }
            }

            //Trendlines also get legend entries, but they should appear after the series name.
            var trIndex = 0;
            foreach (var ct in Chart.PlotArea.ChartTypes)
            {
                foreach (var s in ct.Series)
                {
                    foreach (var tl in s.TrendLines)
                    {
                        var entry = Entries?.FirstOrDefault(x => x.Index == index);
                        if (entry != null && entry.Deleted == false)
                        {
                            trIndex++;
                            continue;
                        }
                        var text = tl.GetName(index);
                        GetSerieSize(l, trIndex, text, ref widest, ref highest);
                        trIndex++;
                    }
                }
            }

            index += trIndex;

            var maxIconLength = GetMaxIconLength(Chart, highest);
            entryWidth = maxIconLength + MarginIconText + widest;
            entryHeight = highest;
            index -= deletedEntries;
            switch (l.Position)
            {
                case eLegendPosition.Top:
                case eLegendPosition.Bottom:
                    var fullLength = LeftMargin + entryWidth * index + _marginItemsWidth * (index - 1) + RightMargin;
                    if(fullLength > _maxWidth)
                    {
                        var height = entryHeight * 0.25;
                        var widestLine = 0D;
                        var width = LeftMargin + entryWidth;
                        
                        for(int i = 0; i < index; i++)
                        {
                            if (width + entryWidth + RightMargin > _maxWidth)
                            {
                                height += entryHeight * 1.25;
                                if (width + RightMargin > widestLine)
                                {
                                    widestLine = width + RightMargin;
                                }
                                width = RightMargin + entryWidth;
                            }
                            else
                            {
                                width += entryWidth + _marginItemsWidth;
                            }
                        }

                        //height+= BottomMargin;
                        rect.Width = Math.Max(widestLine, width);
                        rect.Height = height + entryHeight * 1.25; 
                    }
                    else
                    {
                        rect.Width = fullLength;
                        rect.Height = entryHeight * 1.5;
                    }
                    rect.Left = (ChartRenderer.ChartArea.Rectangle.Width - rect.Width) / 2;
                    if (l.Position == eLegendPosition.Top)
                    {                        
                        //Below the title: its top margin (8) + its height + a gap (8), as for the top-right legend.
                        //(Title?.Rectangle.Bottom ?? 0D + MarginHeight never added the margin, as ?? binds weaker than +.)
                        rect.Top = ChartRenderer.Title == null ? MarginHeight : ChartRenderer.Title.Rectangle.Height + 8 + 8;
                    }
                    else
                    {
                        rect.Top = ChartRenderer.ChartArea.Rectangle.Height - rect.Height - BottomMargin - TopMargin;
                    }
                    break;
                case eLegendPosition.Right:
                case eLegendPosition.TopRight:
                case eLegendPosition.Left:
                    rect.Width = LeftMargin + entryWidth + RightMargin;
                    rect.Height = TopMargin + (entryHeight * index) + ((index - 1) * entryHeight * 0.5) + BottomMargin; //use margin as 50% of the entry height and to the top and the bottom.;

                    if (IsExcelVerticalLayout)
                    {
                        //Excel wraps the legend text when the legend, from the keys to the chart edge, would be wider than a share of the chart.
                        //The text box of an entry starts at LeftMargin + maxIconLength + MarginIconText and gets the rest of the rectangle.
                        var maxTextWidth = ChartRenderer.ChartArea.Rectangle.Width * VerticalMaxWidthFactor - GetKeyToText() - TextToChartEdge;
                        _maxWidth = LeftMargin + maxIconLength + MarginIconText + Math.Max(maxTextWidth, MinBarLength);
                    }

                    if (rect.Height > _maxHeight)
                    {
                        rect.Height = _maxHeight;
                    }

                    if(rect.Width > _maxWidth)
                    {
                        rect.Width = _maxWidth;
                        entryWidth = _maxWidth - LeftMargin - RightMargin;
                    }

                    if (l.Position == eLegendPosition.Right ||
                        l.Position == eLegendPosition.TopRight)
                    {
                        rect.Left = ChartRenderer.ChartArea.Rectangle.Width - rect.Width - LeftMargin;
                    }
                    else
                    {
                        rect.Left = LeftMargin + 2;
                    }
                    if (l.Position == eLegendPosition.Left ||
                        l.Position == eLegendPosition.Right)
                    {
                        //Will be set when the plotarea width is calculated.
                        //rect.Top = sc.ChartArea.Rectangle.Height / 2 - rect.Height / 2;
                    }
                    else
                    {
                        if (ChartRenderer.Title == null)
                        {
                            rect.Top = 8 + 8;
                        }
                        else
                        {
                            rect.Top = ChartRenderer.Title.Rectangle.Height + 8 + 8; //Height + Margin Top and Bottom Title
                        }
                    }
                    break;
            }

            return rect;
        }

        private Color GetAccentBasedOnPos(int pos)
        {
            var mod6 = pos % 6;
            //TODO: Only works for base-case. Add support for patterns 1,3 and 4 instead of just 2 as basecase
            return ChartRenderer.Theme.ColorScheme.GetColorByEnum(eSchemeColor.Accent1 + mod6).GetColor();
        }

        private void GetSerieSize(ExcelChartLegend l, int index, string text, ref double widest, ref double highest)
        {
            var entry = l.Entries.FirstOrDefault(x => x.Index == index);
            ExcelTextFont font;
            MeasurementFont mf;
            if (entry == null || entry.Font.IsEmpty)
            {
                font = l.Font;
                mf = l.Font.GetMeasureFont(DefaultFonts2007Style.Legend);
            }
            else
            {
                font = entry.Font;
                mf = entry.Font.GetMeasureFont(DefaultFonts2007Style.Legend);
            }

            if (_ttMeasurer == null)
            {
                _ttMeasurer = new OpenTypeFontTextMeasurer(RenderContext.GetMeasurementShaper(new FontFormatBase(mf)));
            }

            TextMeasurement tm;

            if(text == "")
            {
                //We need at least SOME sort of height or width based on font
                tm = _ttMeasurer.MeasureText("|", mf);
            }
            else
            {
                tm = _ttMeasurer.MeasureText(text, mf);
            }

            _seriesHeadersMeasure.Add(tm);

            if (tm.Width > widest)
            {
                widest = tm.Width;
            }

            if (tm.Height > highest)
            {
                highest = tm.Height;
            }
        }

        private double GetMaxIconLength(ExcelChart ct, double highestText)
        {
            var maxIconLength = 0D;
            foreach(var c in ct.PlotArea.ChartTypes)
            {
                var il = LegendIconRenderer.GetIconLength(c, highestText, true);
                if (il > maxIconLength)
                {
                    maxIconLength = il;
                }
                if (ChartTypeFallback.GetRenderChartType(c) == eChartType.Pie && maxIconLength < MinPieLength)
                {
                    maxIconLength = MinPieLength;
                }                
            }
            return maxIconLength;
        }


        /// <summary>
        /// If the legend lists the series of a chart type in reverse order, so it matches how the series are drawn.
        /// Clustered bar charts are drawn bottom-up, so they are reversed unless the category axis is reversed.
        /// Stacked bars are stacked left to right, so their legend keeps the series order, as in Excel.
        /// Stacked columns and areas are stacked bottom-up, so a vertical legend (left or right) lists them top-down, starting with the last series, as in Excel.
        /// </summary>
        private static bool IsLegendOrderReversed(ExcelChart ct, eLegendPosition pos)
        {
            if (ct.IsTypeBar())
            {
                if (ct.IsTypeStacked() || ct.IsTypePercentStacked())
                {
                    return false;
                }
                return ct.XAxis.Orientation == eAxisOrientation.MinMax;
            }
            if ((ct.IsTypeColumn() || ct.IsTypeArea()) && (ct.IsTypeStacked() || ct.IsTypePercentStacked()))
            {
                var isVerticalLegend = pos == eLegendPosition.Left || pos == eLegendPosition.Right || pos == eLegendPosition.TopRight;
                return isVerticalLegend && (ct.YAxis == null || ct.YAxis.Orientation == eAxisOrientation.MinMax);
            }
            if (ct.IsTypeColumn())
            {
                return ct.XAxis.Orientation == eAxisOrientation.MaxMin;
            }
            return false;
        }

        /// <summary>
        /// A bar or column chart with a single series lists the categories in the legend instead of the series,
        /// when it varies colors by point or when any data point has its own formatting (c:dPt).
        /// </summary>
        private bool IsLegendPerPoint()
        {
            if (Chart.PlotArea.ChartTypes.Count != 1) return false;
            var ct = Chart.PlotArea.ChartTypes[0];
            if ((ct.IsTypeBar() || ct.IsTypeColumn()) == false || ct.Series.Count != 1) return false;
            return Chart.VaryColors || (ct.Series[0] is ExcelBarChartSerie bs && bs.DataPoints.Count > 0);
        }

        internal DrawingLegendSerie SetLegendSeries(double entryWidth, double entryHeight)
        {
            int index;
            DrawingLegendSerie pSls = null;
            var pos = Chart.Legend.Position;
            var maxIconLength = GetMaxIconLength(Chart, entryHeight);
            if (IsLegendPerPoint())
            {
                LegendIconRenderer.SetBarLegendSingle(ChartRenderer, this, entryWidth, entryHeight, maxIconLength);
            }
            else
            {
                //var totSeriesCount = Chart.PlotArea.ChartTypes.Sum(x => x.Series.Count)-1;
                int entryIx = 0;
                int prevCtSeriesCount = 0;
                index = 0;
                foreach (var ct in Chart.PlotArea.ChartTypes)
                {
                    int ix, end;
                    
                    if (IsLegendOrderReversed(ct, pos))
                    {
                        ix = ct.Series.Count - 1;
                        end = -1;
                        index = ix+prevCtSeriesCount;
                    }
                    else
                    {
                        ix = 0;
                        end = ct.Series.Count;
                    }

                    while (ix != end)
                    {
                        var s = ct.Series[ix];
                        var entry = Entries?.FirstOrDefault(x => x.Index == entryIx);
                        if (entry == null || entry.Deleted == false)
                        {
                            var sls = new DrawingLegendSerie();

                            switch (ChartTypeFallback.GetRenderChartType(ct))
                            {
                                case eChartType.Line:
                                case eChartType.LineMarkers:
                                case eChartType.LineMarkersStacked:
                                case eChartType.LineMarkersStacked100:
                                case eChartType.LineStacked:
                                case eChartType.LineStacked100:
                                    LegendIconRenderer.SetLineLegend(ChartRenderer, this, ct, index, pSls, s, sls, entryWidth, entryHeight, maxIconLength);
                                    break;
                                case eChartType.ColumnClustered:
                                case eChartType.ColumnStacked:
                                case eChartType.ColumnStacked100:
                                case eChartType.BarClustered:
                                case eChartType.BarStacked:
                                case eChartType.BarStacked100:
                                    LegendIconRenderer.SetBarLegend(ChartRenderer, this, ct, index, pSls, s, sls, entryWidth, entryHeight, maxIconLength);
                                    break;
                                case eChartType.Pie:
                                case eChartType.PieExploded:
                                    if (ix == 0)
                                    {
                                        string defaultTxtFillColor = "";
                                        if (ShapeDefaultFont == null || ShapeDefaultFont.FontColor.IsEmpty)
                                        {
                                            defaultTxtFillColor = "#" + ChartRenderer.InbuiltStyleFontColor.Value.ToColorString();
                                        }
                                        else
                                        {
                                            defaultTxtFillColor = "#" + ShapeDefaultFont.FontColor.ToColorString();
                                        }
                                        var preCount = SeriesIcon?.Count ?? 0;
                                        LegendIconRenderer.SetPieLegend(ChartRenderer, this, ct, index, pSls, s, sls, entryWidth, entryHeight, maxIconLength, defaultTxtFillColor);
                                        pSls = null;
                                        sls = null;
                                    }
                                    else
                                    {
                                        //A pie chart only shows its first series, and the legend lists that series' categories.
                                        //Other series get no legend entry.
                                        sls = null;
                                    }
                                    break;
                                default:
                                    break;
                            }
                            if (Chart.Legend.Position == eLegendPosition.Top ||
                                Chart.Legend.Position == eLegendPosition.Bottom)
                            {
                                //if (sls.Textbox.Bottom > Rectangle.Bottom)
                                //{
                                //    break;
                                //}
                            }
                            else
                            {
                                //An entry whose text wraps is higher than the estimate the rectangle was made with.
                                //LayoutVerticalLegend stacks the entries with their real height, and RemoveOverflowingEntries removes those that do not fit,
                                //so the entries are only cut here for the other legends. Before, a wrapped entry was dropped.
                                if (IsExcelVerticalLayout == false && sls != null && sls.Textbox != null && sls.Textbox.Bottom > Rectangle.Height)
                                {
                                    break;
                                }
                            }

                            if (sls != null)
                            {
                                if(sls.Textbox != null)
                                {
                                    if(ShapeDefaultFont == null || ShapeDefaultFont.FontColor.IsEmpty)
                                    {
                                        sls.Textbox.Style.FillColor = "#" + ChartRenderer.InbuiltStyleFontColor.Value.ToColorString();
                                    }
                                    else
                                    {
                                        sls.Textbox.Style.FillColor = "#" + ShapeDefaultFont.FontColor.ToColorString();
                                    }
                                }
                                
                                SeriesIcon.Add(sls);
                            }
                            pSls = sls;
                        }
                        if (ix < end)
                        {
                            ix++;
                            index++;
                        }
                        else
                        {
                            ix--;
                            index--;
                        }
                        prevCtSeriesCount = ct.Series.Count;
                        entryIx++;
                    }
                }
            }
            return pSls;
        }

        private void SetLegendTrendlines(double entryWidth, double entryHeight, DrawingLegendSerie pSls)
        {
            int index = SeriesIcon.Count;
            var pos = Chart.Legend.Position;
            foreach (var ct in Chart.PlotArea.ChartTypes)
            {
                int ix, end;
                if (ct.IsTypeBar())
                {
                    ix = ct.Series.Count - 1;
                    end = -1;
                }
                else
                {
                    ix = 0;
                    end = ct.Series.Count;
                }

                while (ix != end)
                {
                    var s = ct.Series[ix];
                    foreach (var tl in s.TrendLines)
                    {
                        var sls = new DrawingLegendSerie();

                        SetTrendlineLegend(ct, ix, index, pSls, pos, tl, sls, entryWidth, entryHeight);

                        if (sls.Textbox.Bottom > Rectangle.Height)
                        {
                            if(sls.Textbox.Bottom < _maxHeight)
                            {
                                //E.g. if entryWidth is larger than _maxWidth
                                //the line was wrapped.
                                //In that case we need to increase height by (at least) one line
                                Rectangle.Height = sls.Textbox.Bottom;
                            }
                            else
                            {
                                return;
                            }
                        }

                        SeriesIcon.Add(sls);
                        pSls = sls;
                        index++;

                    }
                    if (ix < end)
                    {
                        ix++;
                    }
                    else
                    {
                        ix--;
                    }
                }
            }
        }
        private void SetTrendlineLegend(ExcelChart ct, int serieIndex, int entryIndex, DrawingLegendSerie pSls, eLegendPosition pos, ExcelChartTrendline tl, DrawingLegendSerie sls, double entryWidth, double entryHeight)
        {

            var si = LegendIconRenderer.GetTrendLineSeriesIcon(ChartRenderer, ct, this, tl, pSls, entryWidth, entryHeight);
            sls.SeriesIcon = si;

            var tbLeft = si.X1 + LineLength + MarginIconText;
            var tbTop = si.Y2 - entryHeight * 0.5;    //TODO:Should probably be font ascent 
            double tbWidth;
            tbWidth = LegendIconRenderer.GetTextBoxWidth(this, tbLeft);

            var tbHeight = entryHeight;
            sls.Textbox = new DrawingTextBody(RenderContext, Chart, Rectangle, DefaultFonts2007Style.DataLabels, tbLeft, tbTop, tbWidth, tbHeight, false, true);

            var entry = Chart.Legend.Entries.FirstOrDefault(x => x.Index == entryIndex);
            var headerText = tl.GetName(serieIndex);
            ExcelDrawingParagraph p;
            if (entry == null || entry.Font.IsEmpty)
            {
                p = Chart.Legend.TextBody.Paragraphs.FirstOrDefault();
            }
            else
            {
                p = entry.TextBody.Paragraphs.FirstOrDefault();
            }

            if (p == null)
            {
                sls.Textbox.AddParagraph(headerText);
            }
            else
            {
                sls.Textbox.ImportParagraph(p, 0, headerText);
            }
        }
        public override void AppendRenderItems(List<Transform> renderItems)
        {
            var groupItem = new GroupRenderItem(ChartRenderer.Bounds);
            groupItem.Name = "Legend";
            groupItem.Top = Rectangle.Top;
            groupItem.Left = Rectangle.Left;
            renderItems.Add(groupItem);

            //The rectangle is position using the group transform, so we need to set the rectangle position to 0,0
            Rectangle.Top = 0;
            Rectangle.Left = 0;

            groupItem.ChildObjects.Add(Rectangle);
            foreach(var s in SeriesIcon)
            {
                var parent = groupItem;
                if (s.OffsetX != 0 || s.OffsetY != 0)
                {
                    //The entry is moved by a group of its own, so the key, marker and text move together.
                    parent = new GroupRenderItem(ChartRenderer.Bounds);
                    parent.Name = "LegendEntry";
                    parent.Left = s.OffsetX;
                    parent.Top = s.OffsetY;
                    parent.Parent = groupItem;
                }
                if(s.SeriesIcon != null) s.SeriesIcon.Parent = parent;
                if(s.MarkerBackground != null) s.MarkerBackground.Parent = parent;
                if (s.MarkerIcon != null) s.MarkerIcon.Parent = parent;
                //renderItems.Add(s.Textbox);
                if(s.Textbox != null) s.Textbox.Parent = parent;
            }
        }
        internal override Color? DefaultFillColor => Color.Transparent;

        internal override Color? DefaultBorderColor => Color.Transparent;

        public float MarginItemsWidth => _marginItemsWidth;

        public double MaxWidth => _maxWidth;
        internal override Color? GetDefaultFillColor()
        {
            return DefaultFillColor;
        }

        public double MaxHeight => _maxHeight;

        public List<TextMeasurement> SeriesHeadersMeasure => _seriesHeadersMeasure;

        internal override Color? GetDefaultBorderColor()
        {
            return DefaultBorderColor;
        }

        internal double GetBottomOverlay(double overlayValue)
        {
            if (Chart.Legend.Overlay)
            {
                return overlayValue;
            }
            else
            {
                return LayoutRectangle.GlobalBottom;
            }
        }

        /// <summary>
        /// The space the legend takes from the plot area. Excel reserves the space of the automatically sized legend at its position,
        /// even if the legend has a manual layout that gives it another size and position. Without a manual layout this is the legend rectangle.
        /// </summary>
        internal RectRenderItem LayoutRectangle { get; private set; }

        public List<DrawingLegendSerie> SeriesIcon { get; } = new List<DrawingLegendSerie>();

        public eLegendPosition Position => ChartRenderer.Chart.Legend?.Position ?? eLegendPosition.Right;

        public EPPlusReadOnlyList<ExcelChartLegendEntry> Entries => ChartRenderer.Chart.Legend.Entries;

        public ExcelTextBody TextBody => ChartRenderer.Chart.Legend.TextBody;

        public bool Overlay => ChartRenderer.Chart.Legend.Overlay;

        /// <summary>
        /// True for a left, right or top-right legend without a manual layout in a chart without pie or doughnut series.
        /// Such a legend is laid out by <see cref="LayoutVerticalLegend"/>, and the plot area ends <see cref="PlotAreaToKeyGap"/> before its keys.
        /// </summary>
        internal bool IsExcelVerticalLayout { get; private set; }
    }
}