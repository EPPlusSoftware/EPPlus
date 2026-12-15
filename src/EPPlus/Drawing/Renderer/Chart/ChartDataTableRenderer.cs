/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  20/08/2026         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/

using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.DrawingRenderer.RenderItems.SvgItem;
using EPPlus.DrawingRenderer.ShapeDefinitions;
using EPPlus.Export.ImageRenderer.Svg.Chart.Util;
using EPPlus.Fonts.OpenType.Integration;
using EPPlus.Graphics;
using EPPlusImageRenderer;
using EPPlusImageRenderer.RenderItems;
using EPPlusImageRenderer.Svg;
using OfficeOpenXml.Core;
using OfficeOpenXml.Core.Worksheet.Fonts.GenericFontMetrics;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Renderer.Chart.Defaults;
using OfficeOpenXml.Drawing.Renderer.TextBox;
using OfficeOpenXml.FormulaParsing.Excel.Functions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Information;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.Interfaces.Drawing.Text;
using OfficeOpenXml.LoadFunctions;
using OfficeOpenXml.Style;
using OfficeOpenXml.Style.XmlAccess;
using OfficeOpenXml.Utils.EnumUtils;
using OfficeOpenXml.Utils.String;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Linq;
using static OfficeOpenXml.ExcelErrorValue;

namespace OfficeOpenXml.Drawing.Renderer.Chart
{
    internal class ChartDataTableRenderer : ChartDrawingObjectWithBackground, ILegendKeyContainer
    {
        ExcelChartDataTable _dataTable;
        float _marginItemsWidth;
        public double _maxWidth, _maxHeight;
        public float MarginItemsWidth => _marginItemsWidth;
        List<TextMeasurement> _seriesHeadersMeasure = new List<TextMeasurement>();
        public double MaxWidth => _maxWidth;

        public double MaxHeight => _maxHeight;
        public List<TextMeasurement> SeriesHeadersMeasure => _seriesHeadersMeasure;

        public List<DrawingLegendSerie> SeriesIcon { get;  }=new List<DrawingLegendSerie>();
        public List<List<DrawingTextBody>> DataTableRenderItems { get; set; } = new List<List<DrawingTextBody>>();

        internal override Color? DefaultFillColor => GetDefaultFillColor();

        internal override Color? DefaultBorderColor => GetDefaultBorderColor();

        public eLegendPosition Position => eLegendPosition.Left;

        public EPPlusReadOnlyList<ExcelChartLegendEntry> Entries => null;

        public ExcelTextBody TextBody => _dataTable.TextBody;

        public bool IsHeaderBottomAxis { get; }

        double _dataTableWidth, _columnsWidth;
        internal ChartDataTableRenderer(ChartRenderer svgChart) : base(svgChart)
        {
            _dataTable = svgChart.Chart.PlotArea.DataTable;
            Rectangle = new RectRenderItem(svgChart.Plotarea.Rectangle);
            LeftMargin = RightMargin = 3;   
            TopMargin = BottomMargin = 3;
            MeasurementFont mf;
            if(_dataTable.HasFont)
            {
                mf = _dataTable.Font.GetMeasureFont(DefaultFonts2007Style.DataTable);
            }
            else
            {
                mf = Chart.Font.GetMeasureFont(DefaultFonts2007Style.DataTable);
            }

            var ba = svgChart.HorizontalAxis?.Axis.ActualAxisPosition == eAxisPosition.Bottom ? svgChart.HorizontalAxis : svgChart.SecondHorizontalAxis;
            if(ba==null || svgChart.Chart.IsTypeBar())
            {
                IsHeaderBottomAxis = false;
            }
            else
            {
                IsHeaderBottomAxis = ba.IsDateAutoAxis == false || ba.Axis.IsDate;
            }

            _marginItemsWidth = mf.Size / 2;
            _maxWidth = svgChart.ChartArea.Rectangle.Width - svgChart.ChartArea.LeftMargin - svgChart.ChartArea.RightMargin;
            _maxHeight = svgChart.ChartArea.Rectangle.Height * (3D / 4D) - svgChart.ChartArea.TopMargin - svgChart.ChartArea.RightMargin; //We set max height to 3/4 of the chart area height. The data table will be placed below the plot area. The remaining 1/4 of the chart area height is reserved for the legend and plot area.
            Rectangle.Width = _maxWidth;   //Set to max. Adjust later to actual width
            Rectangle.Height = _maxHeight; //Set to max. Adjust later to actual height
            var items = new List<List<DrawingTextBody>>();
            var headers = new List<DrawingTextBody>();
            items.Add(headers);

            ExcelDrawingParagraph paragraph;
            if (_dataTable.HasFont)
            {
                paragraph = _dataTable.TextBody.Paragraphs.FirstOrDefault();
            }
            else
            {
                paragraph = null;
            }

            double entryWidth = 0, entryHeight = 0;
            //Separate header row on date axis            
            List<List<object>> values;
            if (Chart.IsTypeBar())
            {
                svgChart.VerticalAxis.Axis.GetSeriesValues(out _, out _, out values); 
            }
            else
            {
                svgChart.HorizontalAxis.Axis.GetSeriesValues(out _, out _, out values);
            }
            var nf = GetFormatTranslator(svgChart);
            var defaultFont = new MeasurementFont() { Size = 10 };
            var count = svgChart.GetMaxSerieCount();
            entryWidth = _maxWidth / count;
            //Date axis: columns in date order, as Excel plots them. columnOrder is also used for the series rows below.
            var columnOrder = GetDateColumnOrder(svgChart, values[0]);
            var headerValues = columnOrder == null ? values[0] : columnOrder.Select(i => values[0][i]).ToList();
            foreach (var v in headerValues)
            {
                var tb = new DrawingTextBody(RenderContext, svgChart.Chart, Rectangle, defaultFont, true);
                object value;
                if (v is object[] arr)
                {
                    value = arr[3];
                }
                else
                {
                    value = v;
                }
                //Date cells are read as DateTime: format them with the axis format, as the axis labels are, not with DateTime.ToString().
                if (value is DateTime dt)
                {
                    value = dt.ToOADate();
                }

                if (ConvertUtil.IsExcelNumeric(value))
                {
                    tb.AddParagraph(ConvertUtil.GetValueDouble(value), nf, entryWidth, paragraph);
                }
                else
                {
                    var s = value?.ToString() ?? "";
                    if (paragraph == null)
                    {
                        tb.AddParagraph(s);
                    }
                    else
                    {
                        tb.ImportParagraph(paragraph, 0, s);
                    }
                }
                headers.Add(tb);
                if (entryWidth < tb.Width)
                {
                    entryWidth = tb.Width;
                }
                if (entryHeight < tb.Height)
                {
                    entryHeight = tb.Height;
                }
                _seriesHeadersMeasure.Add(new TextMeasurement((float)tb.Width, (float)tb.Height));
            }

            DataTableRenderItems.Add(headers);

            _dataTableWidth = GetDataTableWidth(svgChart, _dataTable);
            if (_dataTableWidth / count < entryWidth)
            {
                entryWidth = _dataTableWidth / count;
            }
            //Create the source data for the data table from the series.
            DrawingLegendSerie pSls = null;
            int index = 0;
            int seriesIndex=0;
            var maxIconLength = LegendIconRenderer.GetIconLength(Chart, entryHeight, false);
            foreach (var ct in svgChart.Chart.PlotArea.ChartTypes)
            {
                var isBar = ct.IsTypeBar();
                foreach (ExcelChartStandardSerie serie in ct.Series.OrderBy(x => isBar?ct.Series.Count-((ExcelChartStandardSerie)x).Index : ((ExcelChartStandardSerie)x).Index)) //Barcharts are ordered reversed.
                {
                    //Create the legend column
                    var sls = new DrawingLegendSerie();
                    if (ct.IsTypeLine())
                    {
                        LegendIconRenderer.SetLineLegend(ChartRenderer, this, ct, seriesIndex + serie.Index, pSls, serie, sls, entryWidth, entryHeight, maxIconLength);
                        SeriesIcon.Add(sls);
                    }
                    else if (ct.IsTypeColumn() || ct.IsTypeBar())
                    {
                        LegendIconRenderer.SetBarLegend(ChartRenderer, this, ct, seriesIndex + serie.Index, pSls, serie, sls, entryWidth, entryHeight, maxIconLength);
                        SeriesIcon.Add(sls);
                    }
                    else if (ct.IsTypePie())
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
                        LegendIconRenderer.SetPieLegend(ChartRenderer, this, ct, seriesIndex + serie.Index, pSls, serie, sls, entryWidth, entryHeight, maxIconLength, defaultTxtFillColor);
                    }
                    if(_dataTable.ShowKeys == false)
                    {
                        sls.Textbox.Left = sls.SeriesIcon.Left;
                    }
                    if (_columnsWidth == 0)
                    {
                        _columnsWidth = (_dataTableWidth - (GetLegendColWidth() + ChartRenderer.ChartArea.LeftMargin + ChartRenderer.ChartArea.RightMargin)) / headers.Count;
                    }
                    
                    //Series values use the format of their value axis (source-linked: the series' cell format), not the category format.
                    var valueNf = ct.YAxis?.FormatTranslator ?? nf; 
                    var rows = AddSerieValues(svgChart, paragraph, _columnsWidth, entryHeight, serie, valueNf, columnOrder); 
                    DataTableRenderItems.Add(rows);
                }
                seriesIndex+=ct.Series.Count;
            }
            SetColumnWidth(entryWidth);
        }


        private void SetColumnWidth(double entryWidth)
        {
            var height = GetLegendColHeight(1);
            var r = 1;
            foreach (var lc in SeriesIcon)
            {
                if (_dataTable.ShowKeys)
                {
                    if(lc.SeriesIcon.Top > lc.Textbox.Top)
                    {
                        var diff = lc.SeriesIcon.Top - lc.Textbox.Top;
                        if(lc.SeriesIcon is LineRenderItem line)
                        {
                            line.Y1 = line.Y2 = height + diff;
                        }
                        else
                        {
                            lc.SeriesIcon.Top = height + diff;
                        }
                        lc.Textbox.Top = height;
                    }
                    else
                    {
                        var diff = lc.Textbox.Top - lc.SeriesIcon.Top;
                        if (lc.SeriesIcon is LineRenderItem line)
                        {
                            line.Y1 = line.Y2 = height;
                        }
                        else
                        {
                            lc.SeriesIcon.Top = height;
                        }
                        lc.Textbox.Top = height + diff;
                    }
                }
                else
                {
                    lc.Textbox.Top = height;
                }
                height += GetLegendColHeight(r++);
            }

            double y = 0;
            r = 0;
            var lcw = GetLegendColWidth();
            foreach (var row in DataTableRenderItems)
            {
                var x = lcw + LeftMargin;
                foreach (var cell in row)
                {
                    cell.Left += x + (_columnsWidth / 2)-(cell.Width / 2);
                    cell.Top += y;
                    x += _columnsWidth;
                }
                y += GetLegendColHeight(r++);
           }
            Rectangle.Height = y;
            Rectangle.Width = lcw + _columnsWidth * DataTableRenderItems[0].Count;
        }

        const float MarginIconText = 1.5f;
        internal double GetLegendColWidth()
        {
            if (SeriesIcon.Count == 0) return 0;
            var w = SeriesIcon.Max(x=>x.Textbox.Width);
            if(_dataTable.ShowKeys)
            {
                return w + SeriesIcon.Max(x=>x.SeriesIcon?.Width??0) + MarginIconText;
            }
            return w;
        }
        private double GetLegendColHeight(int row)
        {
            var h = 0D;
            if (row > 0)
            {
                h = SeriesIcon[row-1].Textbox.Height;
                if (_dataTable.ShowKeys)
                {
                    var sih = SeriesIcon[row-1].SeriesIcon.Height;
                    var mih = SeriesIcon[row-1].MarkerIcon?.Height ?? 0D;
                    h = Math.Max(mih, Math.Max(h, sih));
                }
            }
            foreach(var cell in DataTableRenderItems[row])
            {
                if (cell.Height > h) h = cell.Height;
            }
            return h;
        }

        private double GetDataTableWidth(ChartRenderer svgChart, ExcelChartDataTable chartDataTable)
        {
            var width = svgChart.ChartArea.Rectangle.Width - svgChart.ChartArea.LeftMargin - svgChart.ChartArea.RightMargin;
            if(svgChart.Legend==null || svgChart.Chart.Legend.Position==eLegendPosition.Top || svgChart.Chart.Legend.Position == eLegendPosition.Bottom)
            {
                return width;
            }
            else
            {
                return width - svgChart.Legend.Rectangle.Width - svgChart.Legend.RightMargin;
            }
        }
        /// <summary>
        /// On a date axis Excel shows the points in date order, so the data table columns are sorted by date.
        /// Returns null when the columns should follow the source order.
        /// </summary>
        private int[] GetDateColumnOrder(ChartRenderer svgChart, List<object> categories)
        {
            var catAxis = Chart.IsTypeBar() ? svgChart.VerticalAxis : svgChart.HorizontalAxis;
            if (catAxis == null || (catAxis.IsDateAutoAxis == false && catAxis.IsDateScale == false)) return null;
            var keys = categories.Select(GetDateKey).ToList();
            return Enumerable.Range(0, keys.Count).OrderBy(i => keys[i]).ToArray();   //OrderBy is stable: equal dates keep the source order.
        }

        private static double GetDateKey(object v)
        {
            var o = v is object[] arr ? arr[3] : v;
            return o is DateTime dt ? dt.ToOADate() : ConvertUtil.GetValueDouble(o, false, true);
        }
        private ExcelFormatTranslator GetFormatTranslator(ChartRenderer svgChart)
        {
            var nf = svgChart.HorizontalAxis.Axis.FormatTranslator;
            //Excel replaces the format with a default date format if the axis is date based.
            if (nf.DataType == ExcelNumberFormatXml.eFormatType.DateTime)
            {
                if (nf.Formats.Count > 0 && nf.Formats[0].NetFormat == "m/d/yyyy")
                {
                    var sdFormat = ExcelNumberFormat.GetFromBuildInFromID(14); //14 is standard regional short date.
                    nf = new ExcelFormatTranslator(sdFormat, 14);
                }
            }
            return nf;
        }
        private ExcelFormatTranslator GetFormattedValues(ChartRenderer svgChart, List<object> values)
        {
            var nf = svgChart.HorizontalAxis.Axis.FormatTranslator;
            //Excel replaces the format with a default date format if the axis is date based.
            if (nf.DataType == ExcelNumberFormatXml.eFormatType.DateTime)
            {
                if (nf.Formats.Count > 0 && nf.Formats[0].NetFormat == "m/d/yyyy")
                {
                    var sdFormat = ExcelNumberFormat.GetFromBuildInFromID(14); //14 is standard regional short date.
                    nf = new ExcelFormatTranslator(sdFormat, 14);
                }
            }
            return nf;
        }

        private List<DrawingTextBody> AddSerieValues(ChartRenderer svgChart, ExcelDrawingParagraph paragraph, double maxWidth, double maxHeight, ExcelChartSerie serie, ExcelFormatTranslator nf, int[] columnOrder)
        {
            var ret = new List<DrawingTextBody>();
            if (string.IsNullOrEmpty(serie.Series)==false)
            {
                var a = new ExcelAddressBase(serie.Series);                
                ExcelWorksheet ws;
                if(string.IsNullOrEmpty(a.WorkSheetName))
                {
                    ws = svgChart.Chart.WorkSheet;
                }
                else
                {   
                    ws = svgChart.Chart.WorkSheet.Workbook.Worksheets[a.WorkSheetName];
                }
                if (ws != null)
                {
                    var range = ws.Cells[a.Address];
                    var styles = ws.Workbook.Styles;
                    var cellFormats = new Dictionary<int, ExcelFormatTranslator>();   //Per style id; most cells share a few styles.
                    foreach (var cell in range)
                    {
                        var tb = new DrawingTextBody(RenderContext, svgChart.Chart, Rectangle, DefaultFonts2007Style.DataTable, true);
                        if (ConvertUtil.IsExcelNumeric(cell.Value))
                        {
                            //Source-linked values keep the number format of their own cell (Excel stores it per point as c:pt/@formatCode).
                            //Still added as a number, so it is rounded to the column width.
                            if (cellFormats.TryGetValue(cell.StyleID, out var cellNf) == false)
                            {
                                cellNf = ValueToTextHandler.GetNumberFormat(cell.StyleID, styles)?.FormatTranslator ?? nf;
                                cellFormats.Add(cell.StyleID, cellNf);
                            }
                            tb.AddParagraph(ConvertUtil.GetValueDouble(cell.Value), cellNf, maxWidth, paragraph);
                        }
                        else
                        {
                            tb.AddParagraph(cell.Value?.ToString() ?? "", paragraph);
                        }
                        ret.Add(tb);
                    }
                }
            }
            else if (serie.StringLiteralsY != null && serie.StringLiteralsY.Length > 0)
            {
                foreach (var se in serie.StringLiteralsY)
                {
                    var tb = new DrawingTextBody(RenderContext, svgChart.Chart, Rectangle, DefaultFonts2007Style.DataTable, true);
                    tb.AddParagraph(se);
                    ret.Add(tb);
                }
            }
            else if (serie.NumberLiteralsY != null && serie.NumberLiteralsY.Length > 0)
            {
                foreach (var nl in serie.NumberLiteralsY)
                {
                    var tb = new DrawingTextBody(RenderContext, svgChart.Chart, Rectangle, DefaultFonts2007Style.DataTable, true);
                    tb.AddParagraph(nl, nf, maxWidth);
                    ret.Add(tb);
                }
            }

            if (columnOrder != null && ret.Count == columnOrder.Length)
            {
                ret = columnOrder.Select(i => ret[i]).ToList();
            }

            return ret;
        }

        internal override Color? GetDefaultFillColor()
        {
            return GetDefaultFillColorForElement(ChartRenderer.Theme,ChartElement.DataTable, (int)Chart.Style);
        }

        internal override Color? GetDefaultBorderColor()
        {
            return GetDefaultBorderColorForElement(ChartRenderer.Theme,ChartElement.DataTable, (int)Chart.Style);
        }

        public override void AppendRenderItems(List<Transform> renderItems)
        {
            var lcw = LeftMargin + GetLegendColWidth() + RightMargin;

            var group = new GroupRenderItem(ChartRenderer.Bounds);
            group.Name = "DataTable";
            group.Left = ChartRenderer.Plotarea.Group.Left - lcw;
            group.Top = GetTop();
            //Render series header column.
            foreach (var li in SeriesIcon)
            {
                if (_dataTable.ShowKeys)
                {
                    group.ChildObjects.Add(li.SeriesIcon);
                    if (li.MarkerBackground != null) group.ChildObjects.Add(li.MarkerBackground);
                    if (li.MarkerIcon != null) group.ChildObjects.Add(li.MarkerIcon);
                }
                group.ChildObjects.Add(li.Textbox);
            }

            AdjustColumnWidthsFromPlotarea(lcw);

            foreach (var row in DataTableRenderItems)
            {
                foreach (var cell in row)
                {
                    group.ChildObjects.Add(cell);
                }
            }
            
            if(_dataTable.ShowOutline)
            {
                CreateOutlineRenderItem(group);
            }
            if(_dataTable.ShowHorizontalBorder)
            {
                CreateHorizontalBorderRenderItem(group);
            }
            if (_dataTable.ShowVerticalBorder)
            {
                CreateVerticalBorderRenderItem(group);
            }
            renderItems.Add(group);
        }

        private void AdjustColumnWidthsFromPlotarea(double lcw)
        {
            if (DataTableRenderItems.Count == 0) return;
            var paw = ChartRenderer.Plotarea.Rectangle.Width;
            Rectangle.Width = lcw + paw;
            _columnsWidth = paw / DataTableRenderItems[0].Count;
            foreach (var row in DataTableRenderItems)
            {
                var ix = 0;
                foreach (var cell in row)
                {
                    cell.ChangeMaxWidth(_columnsWidth);
                    cell.Left = lcw + ix * _columnsWidth + ((_columnsWidth - cell.Width) / 2);
                    ix++;
                }
            }
        }

        private void CreateVerticalBorderRenderItem(GroupRenderItem group)
        {
            var path = new PathRenderItem(group);
            var lcw = LeftMargin+GetLegendColWidth()+RightMargin;
            var bottom = DataTableRenderItems[DataTableRenderItems.Count - 1][0].Bottom;
            for (int c=1;c < DataTableRenderItems[0].Count; c++)
            {
                var left = lcw + c*_columnsWidth;
                path.Commands.Add(new PathCommand(PathCommandType.Move, left, 0, left, bottom));
            }
            path.Style.FillOpacity = 100;
            path.Style.FillColor = "none";
            path.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, _dataTable.Border, ChartRenderer.Chart.StyleManager?.Style?.DataTable.BorderReference.Color, _dataTable.Border.IsEmpty || _dataTable.Border.Width > 0 , GetDefaultBorderColor, 0.75);
        }

        private PathRenderItem CreateHorizontalBorderRenderItem(GroupRenderItem group)
        {
            var path = new PathRenderItem(group);
            var lcw = GetLegendColWidth() + LeftMargin + RightMargin;
            var right = lcw + _columnsWidth * DataTableRenderItems[0].Count;
            for (var r = 1; r < DataTableRenderItems.Count;r++)
            {
                var top = DataTableRenderItems[r][0].Top;
                path.Commands.Add(new PathCommand(PathCommandType.Move, 0, top, right, top));
            }
            path.Style.FillOpacity = 100;
            path.Style.FillColor = "none";
            path.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, _dataTable.Border, ChartRenderer.Chart.StyleManager?.Style?.DataTable.BorderReference.Color, _dataTable.Border.IsEmpty || _dataTable.Border.Width > 0, GetDefaultBorderColor, 0.75);
            return path;
        }

        private PathRenderItem CreateOutlineRenderItem(GroupRenderItem group)
        {
            var path = new PathRenderItem(group);

            var bl = DataTableRenderItems[DataTableRenderItems.Count - 1][0];
            var fc = DataTableRenderItems[1][0];
            var lcw = GetLegendColWidth() + LeftMargin + RightMargin;
            var right = lcw + _columnsWidth * DataTableRenderItems[0].Count;
            path.Commands.Add(new PathCommand(PathCommandType.Move, lcw, 0, right, 0, right, bl.Bottom, lcw, bl.Bottom));
            path.Commands.Add(new PathCommand(PathCommandType.End));
            path.Commands.Add(new PathCommand(PathCommandType.Move, 0, fc.Top, right, fc.Top, right, bl.Bottom, 0, bl.Bottom));
            path.Commands.Add(new PathCommand(PathCommandType.End));
            path.Style.FillOpacity = 100;
            path.Style.FillColor = "none";            
            path.Style.SetDrawingPropertiesBorder(ChartRenderer.Theme, _dataTable.Border, ChartRenderer.Chart.StyleManager?.Style?.DataTable.BorderReference.Color, _dataTable.Border.IsEmpty || _dataTable.Border.Width > 0, GetDefaultBorderColor, 0.75);
            return path;
        }

        private double GetTop()
        {
            var bottom = ChartRenderer.Plotarea.Rectangle.GlobalBottom;
            if (IsHeaderBottomAxis == false)
            {
                if (ChartRenderer.HorizontalAxis?.Axis.Deleted == false && (ChartRenderer.HorizontalAxis.Rectangle?.GlobalBottom ?? 0) > bottom)
                {
                    bottom = ChartRenderer.HorizontalAxis.Rectangle.GlobalBottom;
                }
                if (ChartRenderer.SecondHorizontalAxis?.Axis.Deleted == false && (ChartRenderer.SecondHorizontalAxis.Rectangle?.GlobalBottom ?? 0) > bottom)
                {
                    bottom = ChartRenderer.SecondHorizontalAxis.Rectangle.GlobalBottom;
                }
                return bottom + TopMargin;
            }
            else
            {
                return bottom;
            }
        }
    }
}