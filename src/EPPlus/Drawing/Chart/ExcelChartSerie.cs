/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  01/27/2020         EPPlus Software AB       Initial release EPPlus 5
 *************************************************************************************************/
using OfficeOpenXml.Core.CellStore;
using OfficeOpenXml.Drawing.Interfaces;
using OfficeOpenXml.Drawing.Style.Effect;
using OfficeOpenXml.Drawing.Style.ThreeD;
using OfficeOpenXml.ExternalReferences;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Xml;
namespace OfficeOpenXml.Drawing.Chart
{
    /// <summary>
    /// Base class for chart series for standard charts
    /// </summary>
    public abstract class ExcelChartSerie : XmlHelper, IDrawingStyleBase
    {
        internal ExcelChart _chart;
        string _prefix;
        internal ExcelChartSerie(ExcelChart chart, XmlNamespaceManager ns, XmlNode node, string prefix="c")
            : base(ns, node)
        {
            _chart = chart;
            _prefix = prefix;
        }
        /// <summary>
        /// The header for the chart serie
        /// </summary>
        public abstract string Header { get; set; }
        /// <summary>
        /// Literals for the Y serie, if the literal values are numeric
        /// </summary>
        virtual public double[] NumberLiteralsY { get; protected set; } = null;
        /// <summary>
        /// Literals for the X serie, if the literal values are numeric
        /// </summary>
        virtual public double[] NumberLiteralsX { get; protected set; } = null;
        /// <summary>
        /// Literals for the X serie, if the literal values are strings
        /// </summary>
        virtual public string[] StringLiteralsX { get; protected set; } = null;
        /// <summary>
        /// Literals for the Y serie, if the literal values are strings
        /// </summary>
        virtual public string[] StringLiteralsY { get; protected set; } = null;
        void IDrawingStyleBase.CreatespPr()
        {
            CreatespPrNode();
        }

        /// <summary>
        /// Moves the addresses of the serie after entire rows or columns have been inserted.
        /// </summary>
        /// <param name="changedWs">The worksheet where the rows or columns were inserted. Addresses on other worksheets are not changed.</param>
        /// <param name="from">The first inserted row or column</param>
        /// <param name="count">The number of inserted rows or columns</param>
        /// <param name="shift">Down if rows are inserted, Right if columns are inserted</param>
        internal void UpdateAddressesInsert(ExcelWorksheet changedWs, int from, int count, eShiftTypeInsert shift)
        {
            // Whole columns and rows, like B:B, stay whole.
            if (shift == eShiftTypeInsert.Right)
                UpdateAddresses(changedWs, a => a._fromCol <= 1 && a._toCol >= ExcelPackage.MaxColumns ? a : a.AddColumn(from, count, setRefOnMinMax: false));
            else
                UpdateAddresses(changedWs, a => a._fromRow <= 1 && a._toRow >= ExcelPackage.MaxRows ? a : a.AddRow(from, count, setRefOnMinMax: false));
        }

        /// <summary>
        /// Moves the addresses of the serie after entire rows or columns have been deleted.
        /// </summary>
        /// <param name="changedWs">The worksheet where the rows or columns were deleted. Addresses on other worksheets are not changed.</param>
        /// <param name="from">The first deleted row or column</param>
        /// <param name="count">The number of deleted rows or columns</param>
        /// <param name="shift">Up if rows are deleted, Left if columns are deleted</param>
        internal void UpdateAddressesDelete(ExcelWorksheet changedWs, int from, int count, eShiftTypeDelete shift)
        {
            // Whole columns and rows, like B:B, stay whole.
            if (shift == eShiftTypeDelete.Left)
                UpdateAddresses(changedWs, a => a.DeleteColumn(from, count, adjustMaxCol: false));
            else
                UpdateAddresses(changedWs, a => a.DeleteRow(from, count, adjustMaxRow: false));
        }

        private protected virtual void UpdateAddresses(ExcelWorksheet changedWs, Func<ExcelAddressBase, ExcelAddressBase> update)
        {
            // Only set changed addresses: the setters rewrite the series xml.
            var series = UpdateAddressString(Series, changedWs, update);
            if (series != Series) Series = series;

            var xSeries = UpdateAddressString(XSeries, changedWs, update);
            if (xSeries != XSeries) XSeries = xSeries;

            var header = HeaderAddress;
            // A defined name is moved with the other names in the workbook.
            if (header != null && header is ExcelNamedRange == false && string.IsNullOrEmpty(header.FullAddress) == false)
            {
                var headerAddress = UpdateAddressString(header.FullAddress, changedWs, update);
                if (headerAddress != header.FullAddress) HeaderAddress = new ExcelAddressBase(headerAddress);
            }
        }

        /// <summary>
        /// Applies <paramref name="update"/> to each area of the address that is on <paramref name="changedWs"/>.
        /// Returns the original string if nothing is changed and an empty string if all areas are deleted.
        /// </summary>
        private protected string UpdateAddressString(string address, ExcelWorksheet changedWs, Func<ExcelAddressBase, ExcelAddressBase> update)
        {
            if (string.IsNullOrEmpty(address)) return address;
            var unwrapped = ExcelAddressBase.RemoveEnclosingParentheses(address.Trim());
            if (ExcelCellBase.IsValidAddress(unwrapped) == false) return address;

            var isChanged = false;
            var areas = new List<string>();
            foreach (var area in new ExcelAddressBase(unwrapped).GetAllAddresses())
            {
                // An address without a worksheet refers to the worksheet of the chart.
                var wsName = string.IsNullOrEmpty(area.WorkSheetName) ? _chart.WorkSheet.Name : area.WorkSheetName;
                var updated = area;
                if (area.IsExternal == false && wsName.Equals(changedWs.Name, StringComparison.OrdinalIgnoreCase))
                {
                    updated = update(area);
                    if (updated == null || updated.LocalAddress != area.LocalAddress) isChanged = true;
                    if (updated == null) continue;      // The area is deleted
                }
                areas.Add(area.IsExternal ? area.FullAddress : ExcelCellBase.GetFullAddress(wsName, updated.LocalAddress));
            }

            if (isChanged == false) return address;
            if (areas.Count == 0) return "";
            // A series with more than one area is a union, which Excel writes in parentheses.
            return areas.Count > 1 ? "(" + string.Join(",", areas) + ")" : areas[0];
        }

        /// <summary>
        /// The header address for the serie.
        /// </summary>
        public abstract ExcelAddressBase HeaderAddress { get; set; }
        /// <summary>
        /// The address for the vertical series.
        /// </summary>
        public abstract string Series { get; set; }
        /// <summary>
        /// The address for the horizontal series.
        /// </summary>
        public abstract string XSeries { get; set; }
        ExcelDrawingFill _fill = null;
        /// <summary>
        /// Access to fill properties
        /// </summary>
        public ExcelDrawingFill Fill
        {
            get
            {
                if (_fill == null)
                {
                    _fill = new ExcelDrawingFill(_chart, NameSpaceManager, TopNode, $"{_prefix}:spPr", SchemaNodeOrder);
                }
                return _fill;
            }
        }
        ExcelDrawingBorder _border = null;
        /// <summary>
        /// Access to border properties
        /// </summary>
        public ExcelDrawingBorder Border
        {
            get
            {
                if (_border == null)
                {
                    _border = new ExcelDrawingBorder(_chart, NameSpaceManager, TopNode, $"{_prefix}:spPr/a:ln", SchemaNodeOrder);
                }
                return _border;
            }
        }
        ExcelDrawingEffectStyle _effect = null;
        /// <summary>
        /// Effects
        /// </summary>
        public ExcelDrawingEffectStyle Effect
        {
            get
            {
                if (_effect == null)
                {
                    _effect = new ExcelDrawingEffectStyle(_chart, NameSpaceManager, TopNode, $"{_prefix}:spPr/a:effectLst", SchemaNodeOrder);
                }
                return _effect;
            }
        }
        ExcelDrawing3D _threeD = null;
        /// <summary>
        /// 3D properties
        /// </summary>
        public ExcelDrawing3D ThreeD
        {
            get
            {   
                if (_threeD == null)
                {
                    _threeD = new ExcelDrawing3D(NameSpaceManager, TopNode, $"{_prefix}:spPr", SchemaNodeOrder);
                }
                return _threeD;
            }
        }
        /// <summary>
        /// Number of items in the serie.
        /// </summary>
        public abstract int NumberOfItems { get; }
        /// <summary>
        /// A collection of trend lines for the chart serie.
        /// </summary>
        public abstract ExcelChartTrendlineCollection TrendLines{ get; }
        internal bool HasHeader { get => Header != null || HeaderAddress != null; }

        internal abstract void SetID(string id);
        internal string ToFullAddress(string value)
        {
            if (string.IsNullOrEmpty(value)) return value;
            var unwrapped = ExcelAddressBase.RemoveEnclosingParentheses(value.Trim());
            if (ExcelCellBase.IsValidAddress(unwrapped))
            {
                var address = new ExcelAddressBase(unwrapped);
                if (address.Addresses != null && address.Addresses.Count > 1)
                {
                    return ToChartFormula(address);
                }
                return ExcelCellBase.GetFullAddress(_chart.WorkSheet.Name, unwrapped);
            }
            else
            {
                return value;
            }
        }

        /// <summary>
        /// Returns the address as a chart series formula.
        /// A series with more than one area is a union, which Excel writes in parentheses, for example (Sheet1!$B$2,Sheet1!$B$9).
        /// Areas without a worksheet get the worksheet of the chart.
        /// </summary>
        internal string ToChartFormula(ExcelAddressBase address)
        {
            if (address.Addresses != null && address.Addresses.Count > 1)
            {
                var parts = address.Addresses.Select(x => string.IsNullOrEmpty(x.WorkSheetName) ? ExcelCellBase.GetFullAddress(_chart.WorkSheet.Name, x.LocalAddress) : x.FullAddress);
                return "(" + string.Join(",", parts) + ")";
            }
            return address.FullAddress;
        }

        internal string GetHeaderText(int index)
        {
            var ret = "";
            if(Header != null)
            {
                return Header;
            }
            else if (HeaderAddress != null)
            {
                return GetAddressValue(HeaderAddress);
            }
            else if (this is ExcelChartStandardSerie standardSerie && standardSerie.HasHeaderReference)
            {
                //A reference without an address (an empty c:f). Excel uses the cached text, which is blank if there is no cached point.
                //Exception, found by testing in Excel: if any series in the chart has no c:tx but has a c15:filteredSeriesTitle extension
                //(written by charts created from a template), a reference without a cached point gets the default "Series n" name instead.
                if (standardSerie.HasHeaderCachePoint || ExcelChartStandardSerie.ChartHasUntitledFilteredSerie(_chart) == false)
                {
                    return standardSerie.HeaderCacheText;
                }
            }

            return $"Series{index + 1}";
        }

        private string GetAddressValue(ExcelAddressBase address)
        {
            if (address.IsExternal)
            {
                var wb = _chart.WorkSheet.Workbook;
                if (wb.ExternalLinks.Count < address.ExternalReferenceIndex) return ExcelErrorValue.Values.Ref;
                var extWb = wb.ExternalLinks[address.ExternalReferenceIndex - 1] as ExcelExternalWorkbook;
                if(extWb!=null)
                {
                    if (extWb.Package == null)
                    {
                        var ws = extWb.CachedWorksheets[address.WorkSheetName];
                        return ws.CellValues[address._fromRow, address._fromCol].Value.ToString();
                    }
                    else
                    {
                        var ws = extWb.Package.Workbook.Worksheets[HeaderAddress.WorkSheetName];
                        if (ws != null)
                        {
                            return ws.Cells[HeaderAddress.Address].Offset(0, 0).Text;
                        }
                    }
                }
            }
            else
            {
                ExcelWorksheet ws;
                if (string.IsNullOrEmpty(HeaderAddress.WorkSheetName))
                {
                    ws = _chart.WorkSheet;
                }
                else
                {
                    ws = _chart.WorkSheet.Workbook.Worksheets[HeaderAddress.WorkSheetName];
                }
                if (ws != null)
                {
                    if (HeaderAddress.IsSingleCell)
                    {
                        return ws.Cells[HeaderAddress.Address].Offset(0, 0).Text;
                    }
                    else
                    {
                        var sb = new StringBuilder();
                        foreach (var cell in ws.Cells[HeaderAddress.Address])
                        {
                            if (sb.Length != 0)
                            {
                                sb.Append(" ");
                            }
                            sb.Append(cell.TextMerged);
                        }
                        return sb.ToString();
                    }
                }
            }
            return ExcelErrorValue.Values.Ref;
        }

        internal List<object> GetValues(bool useX, bool useString, bool showHidden, out bool isMultiLevel)
        {
            var l = new List<object>();
            AddFromSerie(l, useX, useString, null, showHidden, out isMultiLevel);
            return l;
        }
        internal void AddFromSerie(List<object> list, bool useX, bool useText, string[] headerInfo, bool showHidden, out bool isMultiLevel, bool doSort=false)
        {
            isMultiLevel = false;
            var values = new List<object>[] {new List<object>(), new List<object>()};

            if (doSort==false)
            {
                if (useX)
                {
                    var max = GetCount(Series, NumberLiteralsY, StringLiteralsY) ?? 0;
                    AddSerieValues(list, useText, headerInfo, ref isMultiLevel, XSeries, NumberLiteralsX, StringLiteralsX, max, showHidden);
                }
                else
                {
                    var max = GetCount(XSeries, NumberLiteralsX, StringLiteralsX) ?? GetCount(Series, NumberLiteralsY, StringLiteralsY)??0;
                    AddSerieValues(list, useText, headerInfo, ref isMultiLevel, Series, NumberLiteralsY, StringLiteralsY, max, showHidden);
                }
            }
            else
            {
                bool isMultiX=false, isMultiY=false;
                var maxY = GetCount(Series, NumberLiteralsY, StringLiteralsY) ?? 0;
                var maxX = GetCount(XSeries, NumberLiteralsX, StringLiteralsX) ?? 0;
                AddSerieValues(values[1], useText, headerInfo, ref isMultiX, Series, NumberLiteralsY, StringLiteralsY, maxX, showHidden);
                AddSerieValues(values[0], useText, headerInfo, ref isMultiY, XSeries, NumberLiteralsX, StringLiteralsX, maxY, showHidden);

                var sorted = values[0]
                    .Zip(values[1], (k, v) => (Key: k, Value: v))
                    .OrderBy(p => GetValue(p.Key), Comparer<object>.Default)
                    .ToList();

                //Sort the list on the xvalues
                if (useX)
                {
                    isMultiLevel = isMultiX;
                    list.AddRange(sorted.Select(x => x.Key).ToList());
                }
                else
                {
                    isMultiLevel = isMultiY;
                    list.AddRange(sorted.Select(x => x.Value).ToList());
                }
            }
        }

        private object GetValue(object v)
        {
            if(v is object[] a)
            {
                return a[0];
            }
            else
            {
                return v;
            }
        }

        private void AddSerieValues(List<object> list, bool useText, string[] headerInfo, ref bool isMultiLevel, string address, double[] numberLiterals, string[] stringLiterals, int maxOtherSeries, bool showHidden)
        {
            var count = Math.Min(GetCount(address, numberLiterals, stringLiterals) ?? maxOtherSeries, maxOtherSeries);

            if (numberLiterals?.Length > 0)
            {
                for (int i = 0; i < numberLiterals.Length; i++)
                {
                    var n = numberLiterals[i];
                    list.Add(n);
                    if (list.Count >= count)
                    {
                        return;
                    }
                }
            }
            else if (stringLiterals?.Length > 0)
            {
                foreach (var s in stringLiterals)
                {
                    list.Add(s);
                    if (list.Count >= count)
                    {
                        return;
                    }
                }
            }
            else
            {
                var a = new ExcelAddressBase(address);
                if (a.ExternalReferenceIndex > 0)
                {
                    GetExternalValues(list, useText, a, count, out isMultiLevel);
                }
                else
                {
                    GetInternalValues(list, useText, headerInfo, a, count, showHidden, out isMultiLevel);
                }
            }
        }
        internal int SeriesCount(bool xOnly)
        {
            var cx = GetCount(XSeries, NumberLiteralsX, StringLiteralsX) ?? 0;
            if (xOnly)
            {
                return cx;
            }
            var cy = GetCount(Series, NumberLiteralsY, StringLiteralsY) ?? 0;
            return cy > cx ? cy : cx;
        }
        /// <summary>
        /// The number of values in the serie.
        /// </summary>
        internal int ValueCount
        {
            get
            {
                return GetCount(Series, NumberLiteralsY, StringLiteralsY) ?? 0;
            }
        }
        private static int? GetCount(string address, double[] numberLiterals, string[] stringLiterals)
        {
            if (ExcelAddressBase.IsValidAddress(address))
            {
                var a = new ExcelAddressBase(address);
                return Math.Max(a.Rows, a.Columns);
            }
            else if(numberLiterals!=null && numberLiterals.Length>0)
            {
                return numberLiterals.Length;
            }
            else if (stringLiterals != null && stringLiterals.Length > 0)
            {
                return stringLiterals.Length;
            }
            return null;
        }

        private void GetInternalValues(List<object> list, bool useText, string[] headerInfo, ExcelAddressBase a, int? count, bool showHidden, out bool isMultiLevel)
        {
            var ws = _chart.WorkSheet.Workbook.Worksheets[a.WorkSheetName];
            if (ws != null)
            {
                GetValuesFromWorksheet(list, useText, headerInfo, a, ws, count, showHidden, out isMultiLevel);
            }
            else
            {
                isMultiLevel = false;
            }
        }

        private void GetValuesFromWorksheet(List<object> list, bool useText, string[] headerInfo, ExcelAddressBase a, ExcelWorksheet ws, int? count, bool showHidden, out bool isMultiLevel)
        {
            var range = ws.Cells[a.Address];
            if (showHidden==false && range.IsHidden)            
            {
                isMultiLevel = false;
                return;
            }
            var i = 0;
            isMultiLevel = range.Rows > 1 && range.Columns > 1;
            object o;
            object[] arr=null;
            for (var r = 0; r < range.Rows; r++)
            {
                if (count.HasValue && list.Count >= count)
                {
                    return;
                }
                if (isMultiLevel)
                {
                    arr = new object[range.Columns];
                    list.Add(arr);
                }
                for (var c = 0; c < range.Columns; c++)
                {
                    var v = range.Offset(r, c, 1, 1);
                    if(showHidden==false && v.IsHidden)
                    {
                        continue;
                    }
                    if (useText)
                    {
                        //The second item is the cell address. GetUniqueValues keys on text + address, so repeated texts get a slot each,
                        //while series sharing the same category cells share the slots.
                        if (headerInfo == null)
                        {
                            o = v.Text;
                        }
                        else
                        {
                            if (v.Style.Numberformat.IsDateFormat && !(v.Value is DateTime) && ConvertUtil.IsNumericOrDate(v.Value))
                            {
                                var d = ConvertUtil.GetValueDouble(v.Value);
                                o=new object[] { v.Text, v.FullAddress, headerInfo[1], DateTime.FromOADate(d) }; //Last value is for sorting.
                            }
                            else
                            {
                                o=new object[] { v.Text, v.FullAddress, headerInfo[1], v.Value };                //Last value is for sorting.
                            }
                        }
                    }
                    else
                    {
                        double d = ConvertUtil.GetValueDouble(v.Value, false, true);
                        if (double.IsNaN((double)d)) d = 0;
                        o = d;
                    }

                    if (isMultiLevel)
                    {
                        arr[c] = o;
                    }
                    else
                    {
                        list.Add(o);
                    }
                }
            }
        }

        private void GetExternalValues(List<object> list, bool useText, ExcelAddressBase a, int? count, out bool isMultiLevel)
        {
            var wb = _chart.WorkSheet.Workbook;
            isMultiLevel = false;
            if (wb.ExternalLinks.Count > a.ExternalReferenceIndex) return;

            var extRef = wb.ExternalLinks[a.ExternalReferenceIndex - 1];
            if (extRef.ExternalLinkType != ExternalReferences.eExternalLinkType.ExternalWorkbook) return;
            var extWb = extRef as ExcelExternalWorkbook;
            if (extWb.Package == null)
            {
                var ws = extWb.CachedWorksheets[a.WorkSheetName];
                if (ws != null)
                {
                    var i = 0;
                    object[] arr=null;
                    for (var r = a._fromRow; r <= a._toRow; r++)
                    {
                        if(isMultiLevel)
                        {
                            arr = new object[a.Columns];
                            list.Add(arr);
                        }
                        for (var c = a._fromCol; c <= a._toCol; c++)
                        {
                            var v = ws.CellValues[r, c];
                            if (useText)
                            {
                                if(isMultiLevel)
                                {
                                    arr[c] = v.Value;
                                }
                                else
                                {
                                    list.Add(v.Value);
                                }
                            }
                            else
                            {
                                double d = ConvertUtil.GetValueDouble(v.Value, false, true);
                                if (double.IsNaN((double)d)) d = 0;
                                if (isMultiLevel)
                                {
                                    arr[c] = d;
                                }
                                else
                                {
                                    list.Add(d);
                                }
                            }
                            if(count.HasValue && list.Count >= count)
                            {
                                return;
                            }
                        }
                    }
                }
            }
        }
        private double GetSerieValue(List<object> prevList, double d, int i)
        {
            var ix = i-1;
            while (ix >= 0)
            {
                if (prevList.Count > i && ConvertUtil.IsExcelNumeric(prevList[ix]))
                {
                    var v = ConvertUtil.GetValueDouble(prevList[ix], true, true);
                    if (double.IsNaN(v)) v = 0d;
                    if (d > 0 && v > 0)
                    {
                        return v;
                    }
                    else if (d < 0 && v < 0)
                    {
                        return v;
                    }
                }
                ix--;
            }
            return 0d;
        }
    }
}
