/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                   Change
 *************************************************************************************************
  02/03/2020         EPPlus Software AB       Added
 *************************************************************************************************/
using OfficeOpenXml.ConditionalFormatting;
using OfficeOpenXml.ConditionalFormatting.Contracts;
using OfficeOpenXml.Core;
using OfficeOpenXml.Core.CellStore;
using OfficeOpenXml.DataValidation;
using OfficeOpenXml.DataValidation.Formulas.Contracts;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.FormulaParsing;
using OfficeOpenXml.FormulaParsing.Excel.Functions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using OfficeOpenXml.Table;
using OfficeOpenXml.Table.PivotTable;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Xml;

namespace OfficeOpenXml.Core.Worksheet
{
    internal static class WorksheetRangeInsertHelper
    {
        private const string FilterDatabaseName = "_xlnm._FilterDatabase";

        internal static void InsertRow(ExcelWorksheet ws, int rowFrom, int rows, int copyStylesFromRow)
        {
            // Values below 1 have always meant "copy nothing" in this overload.
            InsertRow(ws, rowFrom, rows, Math.Max(copyStylesFromRow, 0), eRowCopySettings.Styles);
        }

        internal static void InsertRow(ExcelWorksheet ws, int rowFrom, int rows, int copyFromRow, eRowCopySettings copySettings)
        {
            ValidateInsertRow(ws, rowFrom, rows);
            if (copyFromRow < 0 || copyFromRow > ExcelPackage.MaxRows)
            {
                throw new ArgumentOutOfRangeException(nameof(copyFromRow), "copyFromRow must be 0 (copy nothing) or a valid row number.");
            }
            if (copyFromRow > 0 && copyFromRow >= rowFrom && copyFromRow + rows > ExcelPackage.MaxRows)
            {
                // The source row would be shifted out of the worksheet.
                // 0 Copies nothing
                copyFromRow = 0;
            }

            lock (ws)
            {
				ws.Drawings.ReadPositionsAndSize();

                var range = ws.Cells[rowFrom, 1, rowFrom + rows - 1, ExcelPackage.MaxColumns];
                var affectedAddress = GetAffectedRange(range, eShiftTypeInsert.Down);
                WorksheetRangeHelper.ConvertEffectedSharedFormulasToCellFormulas(ws, affectedAddress, true);

                InsertCellStores(ws, rowFrom, 0, rows, 0);

                FixFormulasInsertRow(ws, rowFrom, rows);

                WorksheetRangeHelper.FixMergedCellsRow(ws, rowFrom, rows, false);

                if (copyFromRow > 0 && (copySettings & eRowCopySettings.Styles) == eRowCopySettings.Styles)
                {
                    CopyFromStyleRow(ws, rowFrom, rows, copyFromRow);
                }

                InsertRowTable(ws, rowFrom, rows);
                InsertRowPivotTable(ws, rowFrom, rows);

                InsertFilterAddress(range, affectedAddress, eShiftTypeInsert.Down);
                InsertSparkLinesAddress(range, eShiftTypeInsert.Down, affectedAddress);
                InsertChartSerieAddresses(range, eShiftTypeInsert.Down);
                InsertDataValidation(range, eShiftTypeInsert.Down, affectedAddress, ws, true);
                InsertConditionalFormatting(range, eShiftTypeInsert.Down, affectedAddress, ws, true);

                WorksheetRangeCommonHelper.AdjustDvAndCfFormulasRow(ws, rowFrom, rows);

                if (copyFromRow > 0)
                {
                    // All shifting is done, so the source row is found at its new position.
                    var sourceRow = copyFromRow >= rowFrom ? copyFromRow + rows : copyFromRow;
                    CopyRowProperties(ws, rowFrom, rows, sourceRow, copySettings);
                }

                WorksheetRangeHelper.AdjustDrawingsRow(ws, rowFrom, rows);
            }
        }

        private static void InsertRowTable(ExcelWorksheet ws, int rowFrom, int rows)
        {
            foreach (var tbl in ws.Tables)
            {
                tbl.Address = tbl.Address.AddRow(rowFrom, rows);
                foreach (var col in tbl.Columns)
                {
                    if (string.IsNullOrEmpty(col.CalculatedColumnFormula) == false)
                    {
                        col.CalculatedColumnFormula = ExcelCellBase.UpdateFormulaReferences(col.CalculatedColumnFormula, rows, 0, rowFrom, 0, ws.Name, ws.Name);
                    }
                }
            }
        }

        private static void InsertRowPivotTable(ExcelWorksheet ws, int rowFrom, int rows)
        {
            foreach (var ptbl in ws.PivotTables)
            {
                ptbl.Address = ptbl.Address.AddRow(rowFrom, rows);
                ptbl.CacheDefinition.SourceRange.Address = ptbl.CacheDefinition.SourceRange.AddRow(rowFrom, rows).Address;
            }
        }

        private static void InsertChartSerieAddresses(ExcelRangeBase range, eShiftTypeInsert shift)
        {
            var isColumn = shift == eShiftTypeInsert.Right;
            foreach (var serie in WorksheetRangeHelper.GetChartSeries(range.Worksheet.Workbook))
            {
                serie.UpdateAddressesInsert(range.Worksheet, isColumn ? range._fromCol : range._fromRow, isColumn ? range.Columns : range.Rows, shift);
            }
        }
        internal static void InsertColumn(ExcelWorksheet ws, int columnFrom, int columns, int copyStylesFromColumn)
        {
            ValidateInsertColumn(ws, columnFrom, columns);

            lock (ws)
            {
                ws.Drawings.ReadPositionsAndSize();

                InsertCellStores(ws, 0, columnFrom, 0, columns);

                FixFormulasInsertColumn(ws, columnFrom, columns);

                WorksheetRangeHelper.FixMergedCellsColumn(ws, columnFrom, columns, false);

                AdjustColumns(ws, columnFrom, columns);

                CopyStylesFromColumn(ws, columnFrom, columns, copyStylesFromColumn);

                InsertColumnTable(ws, columnFrom, columns);
                InsertColumnPivotTable(ws, columnFrom, columns);

                var range = ws.Cells[1, columnFrom, ExcelPackage.MaxRows, columnFrom + columns - 1];
                var affectedAddress = GetAffectedRange(range, eShiftTypeInsert.Right);
                InsertFilterAddress(range, affectedAddress, eShiftTypeInsert.Right);
                InsertChartSerieAddresses(range, eShiftTypeInsert.Right);
                InsertSparkLinesAddress(range, eShiftTypeInsert.Right, affectedAddress);
                InsertDataValidation(range, eShiftTypeInsert.Right, affectedAddress, ws, false);
                InsertConditionalFormatting(range, eShiftTypeInsert.Right, affectedAddress, ws, false);

                WorksheetRangeCommonHelper.AdjustDvAndCfFormulasColumn(ws, columnFrom, columns);
			    
                //Adjust drawing positions.
				WorksheetRangeHelper.AdjustDrawingsColumn(ws, columnFrom, columns);
			}
		}

        private static void InsertColumnPivotTable(ExcelWorksheet ws, int columnFrom, int columns)
        {
            foreach (var ptbl in ws.PivotTables)
            {
                if (columnFrom <= ptbl.Address.End.Column)
                {
                    ptbl.Address = ptbl.Address.AddColumn(columnFrom, columns);
                }
                if (columnFrom <= ptbl.CacheDefinition.SourceRange.End.Column)
                {
                    if (ptbl.CacheDefinition.CacheSource == eSourceType.Worksheet)
                    {
                        ptbl.CacheDefinition.SourceRange.Address = ptbl.CacheDefinition.SourceRange.AddColumn(columnFrom, columns).Address;
                    }
                }
            }
        }

        private static void InsertColumnTable(ExcelWorksheet ws, int columnFrom, int columns)
        {
            //Adjust tables
            foreach (var tbl in ws.Tables)
            {
                if (columnFrom > tbl.Address.Start.Column && columnFrom <= tbl.Address.End.Column)
                {
                    InsertTableColumns(columnFrom, columns, tbl);
                }

                tbl.Address = tbl.Address.AddColumn(columnFrom, columns);
                if (columnFrom <= tbl.Address._toCol)
                {
                    foreach (var col in tbl.Columns)
                    {
                        if (string.IsNullOrEmpty(col.CalculatedColumnFormula) == false)
                        {
                            col.CalculatedColumnFormula = ExcelCellBase.UpdateFormulaReferences(col.CalculatedColumnFormula, 0, columns, 0, columnFrom, ws.Name, ws.Name);
                        }
                    }
                }               
            }
        }

        internal static void Insert(ExcelRangeBase range, eShiftTypeInsert shift, bool styleCopy, bool isTable)
        {
            ValidateInsert(range, shift);

            var affectedAddress = GetAffectedRange(range, shift);
            WorksheetRangeHelper.ValidateIfInsertDeleteIsPossible(range, affectedAddress, GetAffectedRange(range, shift, 1), true);

            var ws = range.Worksheet;
            lock (ws)
            {
                var styleList = GetStylesForRange(range, shift);
                WorksheetRangeHelper.ConvertEffectedSharedFormulasToCellFormulas(ws, affectedAddress, true);

                if (shift == eShiftTypeInsert.Down)
                {
                    InsertCellStores(range._worksheet, range._fromRow, range._fromCol, range.Rows, range.Columns, range._toCol);
                }
                else
                {
                    InsertCellStoreShiftRight(range._worksheet, range);
                }
                AdjustFormulasInsert(range, affectedAddress, shift);
                InsertFilterAddress(range, affectedAddress, shift);
                WorksheetRangeHelper.FixMergedCells(ws, range, shift);

                if (styleCopy)
                {
                    SetStylesForRange(range, shift, styleList);
                }

                InsertTableAddress(ws, range, shift, affectedAddress);
                InsertPivottableAddress(ws, range, shift, affectedAddress);

                InsertDataValidation(range, shift, affectedAddress, ws, isTable);
                InsertConditionalFormatting(range, shift, affectedAddress, ws, isTable);

                InsertSparkLinesAddress(range, shift, affectedAddress);

                if (shift == eShiftTypeInsert.Down)
                {
                    WorksheetRangeHelper.AdjustDrawingsRow(ws, range._fromRow, range.Rows, range._fromCol, range._toCol);
                }
                else
                {
                    WorksheetRangeHelper.AdjustDrawingsColumn(ws, range._fromCol, range.Columns, range._fromRow, range._toRow);
                }
            }
        }

        private static void InsertConditionalFormatting(ExcelRangeBase range, eShiftTypeInsert shift, ExcelAddressBase effectedAddress, ExcelWorksheet ws, bool isTable)
        {
            var delCF = new List<IExcelConditionalFormattingRule>();
            //Update Conditional formatting references
            foreach (var cf in ws.ConditionalFormatting)
            {
                var newAddress = InsertSplitAddress(cf.Address, range, effectedAddress, shift, isTable);
                if (newAddress == null)
                {
                    delCF.Add(cf);
                }
                else
                {
                    var cfr = ((ExcelConditionalFormattingRule)cf);

                    if (newAddress.Addresses != null)
                    {
                        string addressList = "";
                        for (int i = 0; i < newAddress.Addresses.Count(); i++)
                        {
                            if ((newAddress.Addresses[i]._toRow + 1 == range._fromRow) && shift != eShiftTypeInsert.Right)
                            {
                                newAddress.Addresses[i] = newAddress.Addresses[i].AddRow(range._fromRow, range.Rows, true, true, true);
                            }

                            if (newAddress.Addresses[i]._toCol + 1 == range._fromCol && shift != eShiftTypeInsert.Down)

                            {
                                if (range.IsFullColumn)
                                {
                                    newAddress.Addresses[i] = newAddress.Addresses[i].AddColumn(range._fromCol, range.Columns, true, true, true);
                                }
                                else if (newAddress.Addresses.Contains(range) == false)
                                {
                                    newAddress.Addresses.Add(range);
                                }
                            }

                            addressList += newAddress.Addresses[i].Address;

                            if (i < (newAddress.Addresses.Count() - 1))
                            {
                                addressList += ",";
                            }
                        }
                        newAddress = new ExcelAddress(addressList);
                    }

                    if (cfr.Address.Address != newAddress.Address)
                    {
                        cfr.Address = new ExcelAddress(newAddress.Address);
                    }
                }
            }

            foreach (var cf in delCF)
            {
                ws.ConditionalFormatting.Remove(cf);
            }
        }
        private static void InsertDataValidation(ExcelRangeBase range, eShiftTypeInsert shift, ExcelAddressBase effectedAddress, ExcelWorksheet ws, bool isTable)
        {
            var delDV = new List<ExcelDataValidation>();
            //Update data validation references
            foreach (ExcelDataValidation dv in ws.DataValidations)
            {
                var newAddress = InsertSplitAddress(dv.Address, range, effectedAddress, shift, isTable);
                if (newAddress == null)
                {
                    delDV.Add(dv);
                }
                else
                {
                    if (dv.Address.Address != newAddress.Address)
                    {
                        ws.DataValidations.dvQuadTree.UpdateAddress(dv.Address, newAddress, dv);
                        dv.SetAddress(newAddress.Address);
                    }
                }
            }
            foreach (var dv in delDV)
            {
                ws.DataValidations.Remove(dv);
            }
            ws.DataValidations.InsertRangeDictionary(range, shift == eShiftTypeInsert.Right || shift == eShiftTypeInsert.EntireColumn);
        }

        private static void InsertFilterAddress(ExcelRangeBase range, ExcelAddressBase effectedAddress, eShiftTypeInsert shift)
        {
            var ws = range.Worksheet;
            if (ws.AutoFilter.Address != null && effectedAddress.Collide(ws.AutoFilter.Address) != ExcelAddressBase.eAddressCollision.No)
            {
                if(shift==eShiftTypeInsert.Down)
                {
                    ws.AutoFilter.Address = ws.AutoFilter.Address.AddRow(range._fromRow, range.Rows);
                }
                else
                {
                    ws.AutoFilter.Address = ws.AutoFilter.Address.AddColumn(range._fromCol, range.Columns);
                }
            }
        }
        private static void InsertSparkLinesAddress(ExcelRangeBase range, eShiftTypeInsert shift, ExcelAddressBase effectedAddress)
        {
            foreach (var slg in range.Worksheet.SparklineGroups)
            {
                if (slg.DateAxisRange!=null && effectedAddress.Collide(slg.DateAxisRange) >= ExcelAddressBase.eAddressCollision.Inside)
                {
                    string address;
                    if (shift == eShiftTypeInsert.Down)
                    {
                        address = slg.DateAxisRange.AddRow(range._fromRow, range.Rows).Address;
                    }
                    else
                    {
                        address = slg.DateAxisRange.AddColumn(range._fromCol, range.Columns).Address;
                    }
                    slg.DateAxisRange = range.Worksheet.Cells[address];
                }

                foreach (var sl in slg.Sparklines)
                {
                    if (shift == eShiftTypeInsert.Down)
                    {
                        if (effectedAddress.Collide(sl.RangeAddress) >= ExcelAddressBase.eAddressCollision.Inside ||
                            range.CollideFullRow(sl.RangeAddress._fromRow, sl.RangeAddress._toRow))
                        {
                            sl.RangeAddress = sl.RangeAddress.AddRow(range._fromRow, range.Rows);
                        }

                        if (sl.Cell.Row>=range._fromRow && sl.Cell.Column >= range._fromCol && sl.Cell.Column <= range._toCol)
                        {
                            sl.Cell = new ExcelCellAddress(sl.Cell.Row + range.Rows, sl.Cell.Column);
                        }
                    }
                    else
                    {                        
                        if (effectedAddress.Collide(sl.RangeAddress) >= ExcelAddressBase.eAddressCollision.Inside ||
                            range.CollideFullColumn(sl.RangeAddress._fromCol, sl.RangeAddress._toCol))
                        {
                            sl.RangeAddress = sl.RangeAddress.AddColumn(range._fromCol, range.Columns);
                        }

                        if (sl.Cell.Column >= range._fromCol && sl.Cell.Row>=range._fromRow && sl.Cell.Row<=range._toRow)
                        {
                            sl.Cell = new ExcelCellAddress(sl.Cell.Row, sl.Cell.Column + range.Columns);
                        }
                    }
                }
            }
        }

        private static void ValidateInsert(ExcelRangeBase range, eShiftTypeInsert shift)
        {
            if (range == null || (range.Addresses != null && range.Addresses.Count > 1))
            {
                throw new ArgumentException("Can't insert into range. ´range´ can't be null or have multiple addresses.", "range");
            }
        }

        private static ExcelAddressBase InsertSplitAddress(ExcelAddressBase address, ExcelAddressBase range, ExcelAddressBase effectedAddress, eShiftTypeInsert shift, bool isTable)
        {
            if (address.Addresses == null)
            {
                return InsertSplitIndividualAddress(address, range, effectedAddress, shift, isTable);
            }
            else
            {
                var newAddress = "";
                foreach (var a in address.Addresses)
                {
                    newAddress += InsertSplitIndividualAddress(a, range, effectedAddress, shift, isTable) + ",";
                }
                return new ExcelAddressBase(newAddress.Substring(0, newAddress.Length - 1));
            }

        }

        private static ExcelAddressBase InsertSplitIndividualAddress(ExcelAddressBase address, ExcelAddressBase range, ExcelAddressBase effectedAddress, eShiftTypeInsert shift, bool isTable)
        {
            if (address.CollideFullColumn(range._fromCol, range._toCol) && (shift == eShiftTypeInsert.Down || shift == eShiftTypeInsert.EntireRow))
            {
                return address.AddRow(range._fromRow, range.Rows, false, false, isTable);
            }
            else if (address.CollideFullRow(range._fromRow, range._toRow) && (shift == eShiftTypeInsert.Right || shift == eShiftTypeInsert.EntireColumn))
            {
                return address.AddColumn(range._fromCol, range.Columns, false, false);
            }
            else
            {
                var collide = effectedAddress.Collide(address);
                if (collide == ExcelAddressBase.eAddressCollision.Partly)
                {
                    var newAddress = "";
                    if (shift == eShiftTypeInsert.Down)
                    {
                        if (address._fromCol < range._fromCol)
                        {
                            newAddress = ExcelCellBase.GetAddress(address._fromRow, address._fromCol, address._toRow, range._fromCol - 1) + ",";
                        }

                        var fromRow = address._fromRow < range._fromRow ? address._fromRow : address._fromRow + range.Rows;
                        var fromCol = Math.Max(range._fromCol, address._fromCol);
                        newAddress += ExcelCellBase.GetAddress(fromRow, fromCol, address._toRow + range.Rows, Math.Min(address._toCol, range._toCol)) + ",";

                        if (address._toCol > range._toCol)
                        {
                            newAddress += ExcelCellBase.GetAddress(address._fromRow, range._toCol + 1, address._toRow, address._toCol) + ",";
                        }
                    }
                    else if (shift == eShiftTypeInsert.Right)
                    {
                        if (address._fromRow < range._fromRow)
                        {
                            newAddress = ExcelCellBase.GetAddress(address._fromRow, address._fromCol, range._fromRow - 1, address._toCol) + ",";
                        }

                        var fromCol = address._fromCol < range._fromCol ? address._fromCol : address._fromCol + range.Columns;
                        var fromRow = Math.Max(range._fromRow, address._fromRow);
                        newAddress += ExcelCellBase.GetAddress(range._fromRow, fromCol, Math.Min(address._toRow, range._toRow), address._toCol + range.Columns) + ",";

                        if (address._toRow > range._toRow)
                        {
                            newAddress += ExcelCellBase.GetAddress(range._toRow + 1, address._fromCol, address._toRow, address._toCol) + ",";
                        }
                    }
                    else
                    {
                        return null;
                    }
                    return new ExcelAddressBase(newAddress.Substring(0, newAddress.Length - 1));
                }
                else if (collide != ExcelAddressBase.eAddressCollision.No)
                {
                    return ShiftAddress(address, range, shift);
                }
            }
            return address;
        }

        private static ExcelAddressBase ShiftAddress(ExcelAddressBase address, ExcelAddressBase range, eShiftTypeInsert shift)
        {
            if (shift == eShiftTypeInsert.Down)
            {
                return address.AddRow(range._fromRow, range.Rows);
            }
            else
            {
                return address.AddColumn(range._fromCol, range.Columns);
            }
        }

        private static void InsertPivottableAddress(ExcelWorksheet ws, ExcelRangeBase range, eShiftTypeInsert shift, ExcelAddressBase effectedAddress)
        {
            foreach (var ptbl in ws.PivotTables)
            {
                if (shift == eShiftTypeInsert.Down)
                {
                    if (ptbl.Address._fromCol >= range._fromCol && ptbl.Address._toCol <= range._toCol)
                    {
                        ptbl.Address = ptbl.Address.AddRow(range._fromRow, range.Rows);
                    }
                }
                else
                {
                    if (ptbl.Address._fromRow >= range._fromRow && ptbl.Address._toRow <= range._toRow)
                    {
                        ptbl.Address = ptbl.Address.AddColumn(range._fromCol, range.Columns);
                    }
                }

                if (ptbl.CacheDefinition.SourceRange.Worksheet==ws)
                {
                    var address = ptbl.CacheDefinition.SourceRange;
                    if (shift == eShiftTypeInsert.Down)
                    {
                        if (address._fromCol >= range._fromCol && address._toCol <= range._toCol)
                        {
                            ptbl.CacheDefinition.SourceRange = ws.Cells[address.AddRow(range._fromRow, range.Rows).Address];
                        }
                    }
                    else
                    {
                        if (address._fromRow >= range._fromRow && address._toRow <= range._toRow)
                        {
                            ptbl.CacheDefinition.SourceRange = ws.Cells[address.AddColumn(range._fromCol, range.Columns).Address];
                        }
                    }
                }
            }
        }

        private static void InsertTableAddress(ExcelWorksheet ws, ExcelRangeBase range, eShiftTypeInsert shift, ExcelAddressBase effectedAddress)
        {
            foreach (var tbl in ws.Tables)
            {               
                if (shift == eShiftTypeInsert.Down)
                {
                    if (tbl.Address._fromCol >= range._fromCol && tbl.Address._toCol <= range._toCol)
                    {
                        tbl.Address = tbl.Address.AddRow(range._fromRow, range.Rows);
                    }
                }
                else
                {
                    if (tbl.Address._fromRow >= range._fromRow && tbl.Address._toRow <= range._toRow)
                    {
                        tbl.Address = tbl.Address.AddColumn(range._fromCol, range.Columns);
                    }
                }

                //Update CalculatedColumnFormula
                var address = tbl.Address.Intersect(range);
                foreach (var col in tbl.Columns)
                {
                    if (string.IsNullOrEmpty(col.CalculatedColumnFormula) == false)
                    {
                        var cf = ExcelCellBase.UpdateFormulaReferences(col.CalculatedColumnFormula, range, effectedAddress, shift, ws.Name, ws.Name);
                        col.SetFormula(cf);
                        if (address != null && tbl.Address._fromCol + col.Position - 1 >= effectedAddress._fromCol)
                        {
                            var fromRow = tbl.ShowHeader && address._fromRow == tbl.Address._fromRow ? address._fromRow + 1 : address._fromRow;
                            var toRow = tbl.ShowTotal ? address._toRow - 1 : address._toRow;
                            var colNo = shift == eShiftTypeInsert.Right ? tbl.Address._fromCol + col.Position + range.Columns : tbl.Address._fromCol + col.Position;
                            col.SetFormulaCells(fromRow, toRow, colNo);
                        }
                    }
                }
            }
        }

        private static List<int> GetStylesForRange(ExcelRangeBase range, eShiftTypeInsert shift)
        {
            var list=new List<int>();
            if(shift==eShiftTypeInsert.Down)
            {
                for(int i=0;i<range.Columns;i++)
                {
                    if(range._fromRow == 1)
                    {
                        list.Add(0);
                    }
                    else
                    {
                        list.Add(range.Offset(-1, i).StyleID);
                    }
                }
            }
            else
            {
                for (int i = 0; i < range.Rows; i++)
                {
                    if (range._fromCol == 1)
                    {
                        list.Add(0);
                    }
                    else
                    {
                        list.Add(range.Offset(i, -1).StyleID);
                    }
                }
            }
            return list;
        }

        private static void SetStylesForRange(ExcelRangeBase range, eShiftTypeInsert shift, List<int> list)
        {
            if (shift == eShiftTypeInsert.Down)
            {
                for (int i = 0; i < range.Columns; i++)
                {
                    range.Offset(0, i,range.Rows,1).StyleID=list[i];
                }
            }
            else
            {
                for (int i = 0; i < range.Rows; i++)
                {
                    
                    range.Offset(i, 0, 1, range.Columns).StyleID = list[i];
                }
            }
        }

        private static ExcelAddressBase GetAffectedRange(ExcelRangeBase range, eShiftTypeInsert shift, int? start=null)
        {
            if (shift == eShiftTypeInsert.Down)
            {                
                return new ExcelAddressBase(start ?? range._fromRow, range._fromCol, ExcelPackage.MaxRows, range._toCol);
            }
            else if (shift == eShiftTypeInsert.Right)
            {
                return new ExcelAddressBase(range._fromRow, start ?? range._fromCol, range._toRow, ExcelPackage.MaxColumns);
            }
            else if (shift == eShiftTypeInsert.EntireColumn)
            {
                return new ExcelAddressBase(1, range._fromCol, ExcelPackage.MaxRows, ExcelPackage.MaxColumns);
            }
            else
            {
                return new ExcelAddressBase(range._fromRow, 1, ExcelPackage.MaxRows, ExcelPackage.MaxColumns);
            }
        }
    
        private static void CopyStylesFromColumn(ExcelWorksheet ws, int columnFrom, int columns, int copyStylesFromColumn)
        {
            //Copy style from another column?
            if (copyStylesFromColumn > 0)
            {
                if (copyStylesFromColumn >= columnFrom)
                {
                    copyStylesFromColumn += columns;
                }

                //Get styles to a cached list, 
                var l = new List<int[]>();
                var sce = new CellStoreEnumerator<ExcelValue>(ws._values, 0, copyStylesFromColumn, ExcelPackage.MaxRows, copyStylesFromColumn);
                lock (sce)
                {
                    while (sce.Next())
                    {
                        if (sce.Value._styleId == 0) continue;
                        l.Add(new int[] { sce.Row, sce.Value._styleId });
                    }
                }

                //Set the style id's from the list.
                foreach (var sc in l)
                {
                    for (var c = 0; c < columns; c++)
                    {
                        if (sc[0] == 0)
                        {
                            var col = ws.Column(columnFrom + c);   //Create the column
                            col.StyleID = sc[1];
                        }
                        else
                        {
                            ws.SetStyleInner(sc[0], columnFrom + c, sc[1]);
                        }
                    }
                }
                var newOutlineLevel = ws.Column(copyStylesFromColumn).OutlineLevel;
                for (var c = 0; c < columns; c++)
                {
                    ws.Column(columnFrom + c).OutlineLevel = newOutlineLevel;
                }
            }
        }

        private static void AdjustColumns(ExcelWorksheet ws, int columnFrom, int columns)
        {
            var csec = new CellStoreEnumerator<ExcelValue>(ws._values, 0, 1, 0, ExcelPackage.MaxColumns);
            var lst = new List<ExcelColumn>();
            foreach (var val in csec)
            {
                var col = val._value;
                if (col is ExcelColumn)
                {
                    lst.Add((ExcelColumn)col);
                }
            }

            //Shift column indexes from columnFrom
            ws.ColumnLookup.Shift(columnFrom, columns);

            for (int i = lst.Count - 1; i >= 0; i--)
            {
                var c = lst[i];
                if (c.ColumnMin >= columnFrom)
                {
                    if (c.ColumnMin + columns <= ExcelPackage.MaxColumns)
                    {
                        c.InternalColMinSetter(c.ColumnMin + columns);
                    }
                    else
                    {
                        c.InternalColMinSetter(ExcelPackage.MaxColumns);
                    }

                    if (c.ColumnMax + columns <= ExcelPackage.MaxColumns)
                    {
                        c.InternalColMaxSetter(c.ColumnMax + columns);
                    }
                    else
                    {
                        c.InternalColMaxSetter(ExcelPackage.MaxColumns);
                    }
                }
                else if (c.ColumnMax >= columnFrom)
                {
                    var cc = c.ColumnMax - columnFrom;
                    c.InternalColMaxSetter(columnFrom - 1);
                    ws.CopyColumn(c, columnFrom + columns, columnFrom + columns + cc);
                }
            }
        }
        private static void AdjustFormulasInsert(ExcelRangeBase range, ExcelAddressBase effectedAddress, eShiftTypeInsert shift)
        {
            //Adjust formulas
            foreach (var ws in range._workbook.Worksheets)
            {
                var workSheetName = range.Worksheet.Name;
                var rowFrom = range._fromRow;
                var columnFrom = range._fromCol;

                foreach (var f in ws._sharedFormulas.Values)
                {
                    if (workSheetName == ws.Name)
                    {
                        var a = new ExcelAddressBase(f.Address);
                        var c = effectedAddress.Collide(a);
                        if (c == ExcelAddressBase.eAddressCollision.Partly && (effectedAddress._fromCol > a._fromCol || effectedAddress._toCol < a._toCol))
                        {
                            throw new Exception("Invalid shared formula"); //This should never happend!
                        }
                        if (f.StartCol >= columnFrom && c != ExcelAddressBase.eAddressCollision.No)
                        {
                            if ((shift == eShiftTypeInsert.Down || shift == eShiftTypeInsert.EntireRow))
                            {
                                var rows = range.Rows;
                                //if (f.StartRow >= rowFrom)
                                //{
                                //    f.StartRow += rows;
                                //    f.EndRow += rows;
                                //}
                                //else if(f.EndRow >= rowFrom)
                                //{
                                //    f.EndRow += rows;
                                //}

                                if (a._fromRow >= rowFrom)
                                {
                                    a._fromRow += rows;
                                    a._toRow += rows;
                                }
                                else if (a._toRow >= rowFrom)
                                {
                                    a._toRow += rows;
                                }
                            }
                            else
                            {
                                var cols = range.Columns;

                                //if (f.StartCol >= columnFrom)
                                //{
                                //    f.StartCol += cols;
                                //    f.EndCol += cols;
                                //}
                                //else if (f.EndCol >= columnFrom)
                                //{
                                //    f.EndCol += cols;
                                //}

                                if (a._fromCol >= columnFrom)
                                {
                                    a._fromCol += cols;
                                    a._toCol += cols;
                                }
                                else if (a._toCol >= columnFrom)
                                {
                                    a._toCol += cols;
                                }
                            }
                            f.Address = ExcelCellBase.GetAddress(a._fromRow, a._fromCol, a._toRow, a._toCol);
                            f.Formula = ExcelCellBase.UpdateFormulaReferences(f.Formula, range, effectedAddress, shift, ws.Name, workSheetName);
                        }
                    }
                    else if (f.Formula.Contains(workSheetName))
                    {
                        f.Formula = ExcelCellBase.UpdateFormulaReferences(f.Formula, range, effectedAddress, shift, ws.Name, workSheetName);
                    }
                    if (f.FormulaType == FormulaType.DataTable)
                    {
                        if (string.IsNullOrEmpty(f.R1CellAddress) == false)
                        {
                            //var c1 = ExcelCellBase.Insert(f.Address, range);                            
                        }
                    }
                }

                var cse = new CellStoreEnumerator<object>(ws._formulas);
                while (cse.Next())
                {
                    if (cse.Value is string v)
                    {
                        if (workSheetName == ws.Name)
                        {
                            cse.Value = ExcelCellBase.UpdateFormulaReferences(v, range, effectedAddress, shift, ws.Name, workSheetName);
                        }
                        else if (v.Contains(workSheetName))
                        {
                            cse.Value = ExcelCellBase.UpdateFormulaReferences(v, range, effectedAddress, shift, ws.Name, workSheetName);
                        }
                    }
                }
            }
        }

        private static void FixFormulasInsertRow(ExcelWorksheet ws, int rowFrom, int rows, int columnFrom=0, int columnTo=ExcelPackage.MaxColumns)
        {
            var sct = new SourceCodeTokenizer(FunctionNameProvider.Empty, NameValueProvider.Empty);
            //Adjust formulas
            foreach (var wsToUpdate in ws.Workbook.Worksheets)
            {
                foreach (var f in wsToUpdate._sharedFormulas.Values)
                {
                    if (ws.Name == wsToUpdate.Name)
                    {
                        if (f.StartCol >= columnFrom)
                        {
                            if (f.StartRow >= rowFrom)
                            {
                                f.StartRow += rows;
                            }
                            if(f.EndRow >= rowFrom)
                            {
                                f.EndRow += rows;
                            }
                            f.Formula = ExcelCellBase.UpdateFormulaReferences(f.Formula, rows, 0, rowFrom, 0, wsToUpdate.Name, ws.Name);
                        }
                    }
                    else if (f.Formula.Contains(ws.Name))
                    {
                        f.Formula = ExcelCellBase.UpdateFormulaReferences(f.Formula, rows, 0, rowFrom, columnFrom, wsToUpdate.Name, ws.Name);
                    }
                }

                var cse = new CellStoreEnumerator<object>(wsToUpdate._formulas);
                while (cse.Next())
                {
                    if (cse.Value is string v)
                    {
                        if (ws.Name == wsToUpdate.Name)
                        {
                            IList<Token> tokens;

                            tokens = GetTokens(wsToUpdate, cse.Row, cse.Column, v);
                            cse.Value = ExcelCellBase.UpdateFormulaReferences(v, rows, 0, rowFrom, 0, wsToUpdate.Name, ws.Name, false, false, tokens);
                        }
                        else if (v.Contains(ws.Name))
                        {
                            var tokens = GetTokens(wsToUpdate, cse.Row, cse.Column, v);
                            cse.Value = ExcelCellBase.UpdateFormulaReferences(v, rows, 0, rowFrom, 0, wsToUpdate.Name, ws.Name, false, false, tokens);
                        }
                        if (v != cse.Value.ToString())
                        {
                            wsToUpdate._formulaTokens.SetValue(cse.Row, cse.Column, null);
                        }

                    }
                }
}
        }

        private static SourceCodeTokenizer _sct = new SourceCodeTokenizer(FunctionNameProvider.Empty, NameValueProvider.Empty);
        private static IList<Token> GetTokens(ExcelWorksheet ws, int row, int column, string formula)
        {
            return string.IsNullOrEmpty(formula) ?
                new List<Token>() :
                (List<Token>)_sct.Tokenize(formula, ws.Name);
        }

        private static void FixFormulasInsertColumn(ExcelWorksheet ws, int columnFrom, int columns)
        {
            foreach (var wsToUpdate in ws.Workbook.Worksheets)
            {
                foreach (var f in wsToUpdate._sharedFormulas.Values)
                {
                    if (ws.Name == wsToUpdate.Name)
                    {
                        if (f.StartCol >= columnFrom) f.StartCol += columns;
                        if (f.EndCol >= columnFrom) f.EndCol += columns;
                        f.Formula = ExcelCellBase.UpdateFormulaReferences(f.Formula, 0, columns, 0, columnFrom, wsToUpdate.Name, ws.Name);
                    }
                    else if (f.Formula.Contains(ws.Name))
                    {
                        f.Formula = ExcelCellBase.UpdateFormulaReferences(f.Formula, 0, columns, 0, columnFrom, wsToUpdate.Name, ws.Name);
                    }
                }

                var cse = new CellStoreEnumerator<object>(wsToUpdate._formulas);
                while (cse.Next())
                {
                    if (cse.Value is string v)
                    {
                        if (ws.Name == wsToUpdate.Name)
                        {
                            cse.Value = ExcelCellBase.UpdateFormulaReferences(v, 0, columns, 0, columnFrom, wsToUpdate.Name, ws.Name);
                        }
                        else if (v.Contains(ws.Name))
                        {
                            cse.Value = ExcelCellBase.UpdateFormulaReferences(v, 0, columns, 0, columnFrom, wsToUpdate.Name, ws.Name);
                        }
                    }
                }
            }
        }
        private static void ValidateInsertColumn(ExcelWorksheet ws, int columnFrom, int columns, int rowFrom = 1, int rows = ExcelPackage.MaxRows)
        {
            ws.CheckSheetTypeAndNotDisposed();
            var d = ws.Dimension;

            if (columnFrom < 1)
            {
                throw (new ArgumentOutOfRangeException("columnFrom can't be lesser that 1"));
            }
            //Check that cells aren't shifted outside the boundries
            if (d != null && d.End.Column > columnFrom && d.End.Column + columns > ExcelPackage.MaxColumns)
            {
                throw (new ArgumentOutOfRangeException("Can't insert. Columns will be shifted outside the boundries of the worksheet."));
            }
            
            var insertRange = new ExcelAddressBase(rowFrom, columnFrom, rowFrom+rows-1, columnFrom + columns - 1);
            FormulaDataTableValidation.HasPartlyFormulaDataTable(ws, insertRange, false, "Can't insert a part of a data table function");
        }

        #region private methods
        private static void ValidateInsertRow(ExcelWorksheet ws, int rowFrom, int rows, int columnFrom = 1, int columns = ExcelPackage.MaxColumns)
        {
            ws.CheckSheetTypeAndNotDisposed();
            var d = ws.Dimension;

            if (rowFrom < 1)
            {
                throw (new ArgumentOutOfRangeException("rowFrom can't be lesser that 1"));
            }

            //Check that cells aren't shifted outside the boundries
            if (d != null && d.End.Row > rowFrom && d.End.Row + rows > ExcelPackage.MaxRows)
            {
                throw (new ArgumentOutOfRangeException("Can't insert. Rows will be shifted outside the boundries of the worksheet."));
            }
                        
            var insertRange=new ExcelAddressBase(rowFrom, columnFrom, rowFrom + rows - 1, columnFrom + columns - 1);
            FormulaDataTableValidation.HasPartlyFormulaDataTable(ws, insertRange, false, "Can't insert into a part of a data table function");
        }
        internal static void InsertCellStores(ExcelWorksheet ws, int rowFrom, int columnFrom, int rows, int columns, int columnTo=ExcelPackage.MaxColumns)
        {
            ws._values.Insert(rowFrom, columnFrom, rows, columns);
            ws._formulas.Insert(rowFrom, columnFrom, rows, columns);
            ws._formulaTokens.Insert(rowFrom, columnFrom, rows, columns);
            ws._commentsStore.Insert(rowFrom, columnFrom, rows, columns);
            ws._threadedCommentsStore.Insert(rowFrom, columnFrom, rows, columns);
            ws._hyperLinks.Insert(rowFrom, columnFrom, rows, columns);
            ws._dataValidationsStore.Insert(rowFrom, columnFrom, rows, columns);
            ws._flags.Insert(rowFrom, columnFrom, rows, columns);
            ws._metadataStore.Insert(rowFrom, columnFrom, rows, columns);
            ws._vmlDrawings?._drawingsCellStore.Insert(rowFrom, columnFrom, rows, columns);
            ws.MergedCells._cells.Insert(rowFrom, columnFrom, rows, columns);

            if (rows==0||columns==0)
            {
                ws.Comments.Insert(rowFrom, columnFrom, rows, columns);
                ws.ThreadedComments.Insert(rowFrom, columnFrom, rows, columns);
                ws._names.Insert(rowFrom, columnFrom, rows, columns, 0, columnTo);
                ws.Workbook.Names.Insert(rowFrom, columnFrom, rows, columns, n => n.Worksheet == ws, 0, columnTo);
            }
            else
            {
                ws.Comments.Insert(rowFrom, columnFrom, rows, 0, 0, columnTo);
                ws.ThreadedComments.Insert(rowFrom, columnFrom, rows, 0, 0, columnTo);
                ws._names.Insert(rowFrom, columnFrom, rows, 0, columnFrom, columnTo);
                ws.Workbook.Names.Insert(rowFrom, columnFrom, rows, 0, n => n.Worksheet == ws, columnFrom, columnTo);
            }
        }
        internal static void InsertCellStoreShiftRight(ExcelWorksheet ws, ExcelAddressBase fromAddress)
        {
            ws._values.InsertShiftRight(fromAddress);
            ws._formulas.InsertShiftRight(fromAddress);
            ws._formulaTokens.InsertShiftRight(fromAddress);
            ws._commentsStore.InsertShiftRight(fromAddress);
            ws._threadedCommentsStore.InsertShiftRight(fromAddress);
            ws._hyperLinks.InsertShiftRight(fromAddress);
            ws._dataValidationsStore.InsertShiftRight(fromAddress);
            ws._flags.InsertShiftRight(fromAddress);
            ws._metadataStore.InsertShiftRight(fromAddress);
            ws._vmlDrawings?._drawingsCellStore.InsertShiftRight(fromAddress);
            ws.MergedCells._cells.InsertShiftRight(fromAddress);

            ws.Comments.Insert(fromAddress._fromRow, fromAddress._fromCol, 0, fromAddress.Columns, fromAddress._toRow, fromAddress._toCol);
            ws.ThreadedComments.Insert(fromAddress._fromRow, fromAddress._fromCol, 0, fromAddress.Columns, fromAddress._toRow, fromAddress._toCol);
            ws._names.Insert(fromAddress._fromRow, fromAddress._fromCol, 0, fromAddress.Columns, fromAddress._fromRow, fromAddress._toRow);
            ws.Workbook.Names.Insert(fromAddress._fromRow, fromAddress._fromCol, 0, fromAddress.Columns, n => n.Worksheet == ws, fromAddress._fromRow, fromAddress._toRow);
        }

        /// <summary>
        /// Copies the row bound properties chosen in <paramref name="settings"/> from <paramref name="sourceRow"/> to the inserted rows.
        /// Called after all addresses have been shifted, so <paramref name="sourceRow"/> is the source row's position after the insert.
        /// </summary>
        private static void CopyRowProperties(ExcelWorksheet ws, int rowFrom, int rows, int sourceRow, eRowCopySettings settings)
        {
            var rowTo = rowFrom + rows - 1;
            if ((settings & eRowCopySettings.Formulas) == eRowCopySettings.Formulas)
            {
                CopyFormulasFromRow(ws, rowFrom, rowTo, sourceRow);
            }
            if ((settings & eRowCopySettings.DataValidations) == eRowCopySettings.DataValidations)
            {
                CopyDataValidationsFromRow(ws, rowFrom, rowTo, sourceRow);
            }
            if ((settings & eRowCopySettings.ConditionalFormatting) == eRowCopySettings.ConditionalFormatting)
            {
                CopyConditionalFormattingFromRow(ws, rowFrom, rowTo, sourceRow);
            }
            if ((settings & eRowCopySettings.AutoFilter) == eRowCopySettings.AutoFilter)
            {
                ExtendAutoFilterFromRow(ws, rowFrom, rowTo, sourceRow);
            }
            if ((settings & eRowCopySettings.Sparklines) == eRowCopySettings.Sparklines)
            {
                CopySparklinesFromRow(ws, rowFrom, rowTo, sourceRow);
            }
            if ((settings & eRowCopySettings.ChartSeries) == eRowCopySettings.ChartSeries)
            {
                ExtendChartSeriesFromRow(ws, rowFrom, rowTo, sourceRow);
            }
        }

        private static void CopyFormulasFromRow(ExcelWorksheet ws, int rowFrom, int rowTo, int sourceRow)
        {
            if (ws._formulas == null) return;

            // Collect first: the cell store must not change while it is enumerated.
            var formulas = new List<KeyValuePair<int, IList<Token>>>();
            using (var cse = new CellStoreEnumerator<object>(ws._formulas, sourceRow, 1, sourceRow, ExcelPackage.MaxColumns))
            {
                while (cse.Next())
                {
                    if (cse.Value == null) continue;
                    // Shared formulas also have the ArrayFormula cell flag, so check the formula type instead.
                    // Calculate stores formulas that need array evaluation, like SUM(A3:B3*2), as dynamic arrays. Those are copied.
                    if (cse.Value is int sfIndex && ws._sharedFormulas[sfIndex].FormulaType == FormulaType.Array &&
                        IsDynamicArrayStart(ws, sourceRow, cse.Column) == false) continue;
                    var formula = ws.GetFormula(sourceRow, cse.Column);
                    if (string.IsNullOrEmpty(formula) == false)
                    {
                        formulas.Add(new KeyValuePair<int, IList<Token>>(cse.Column, SourceCodeTokenizer.Default.Tokenize(formula)));
                    }
                }
            }

            foreach (var f in formulas)
            {
                var isDynamicArray = IsDynamicArrayStart(ws, sourceRow, f.Key);
                var canBeDynamicArray = ws._flags.GetFlagValue(sourceRow, f.Key, CellFlags.CanBeDynamicArray);
                for (var row = rowFrom; row <= rowTo; row++)
                {
                    var formula = GetFormulaForInsertedRow(f.Value, ws.Name, rowFrom, rowTo, sourceRow, row);
                    if (isDynamicArray)
                    {
                        // Only the first cell is set. The output range is determined when the formula is calculated, by EPPlus or Excel.
                        ws.Cells[row, f.Key].CreateArrayFormula(formula, true);
                    }
                    else
                    {
                        ws.SetFormula(row, f.Key, formula);
                        // SetFormula allows dynamic arrays. Keep implicit intersection if the source uses it.
                        ws._flags.SetFlagValue(row, f.Key, canBeDynamicArray, CellFlags.CanBeDynamicArray);
                    }
                }
            }
        }

        /// <summary>
        /// Returns true if the cell is the first cell of a dynamic array formula. False for the other cells in its output range
        /// and for legacy array formulas (Ctrl+Shift+Enter).
        /// </summary>
        private static bool IsDynamicArrayStart(ExcelWorksheet ws, int row, int col)
        {
            if (ws._formulas.GetValue(row, col) is int ix && ws._sharedFormulas[ix].FormulaType == FormulaType.Array)
            {
                var f = ws._sharedFormulas[ix];
                return f.StartRow == row && f.StartCol == col && ws.Workbook.Metadata.IsFormulaDynamic(ws._metadataStore.GetValue(row, col).cm);
            }
            return false;
        }

        /// <summary>
        /// Translates a formula from the source row to one of the inserted rows, like Insert Copied Cells in Excel.
        /// The formula has already been shifted by the insert, so the offset of a relative reference is calculated from the
        /// positions before the insert. Absolute references keep their shifted row.
        /// </summary>
        private static string GetFormulaForInsertedRow(IList<Token> tokens, string wsName, int rowFrom, int rowTo, int sourceRow, int newRow)
        {
            var rows = rowTo - rowFrom + 1;
            var sourceRowBeforeInsert = sourceRow > rowTo ? sourceRow - rows : sourceRow;

            var sb = new StringBuilder();
            var isShiftedSheet = true;  // False if the current reference is to another worksheet or workbook, which the insert has not shifted.
            var isExternal = false;
            foreach (var token in tokens)
            {
                if (token.Value != ":" && (token.TokenTypeIsSet(TokenType.Operator) || token.TokenTypeIsSet(TokenType.Comma)))
                {
                    // A new reference starts. The sheet applies to both ends of a range: in Sheet2!A1:B2 the second address has no sheet token.
                    isShiftedSheet = true;
                    isExternal = false;
                }
                else if (token.TokenTypeIsSet(TokenType.ExternalReference))
                {
                    isExternal = true;
                    isShiftedSheet = false;
                }
                else if (token.TokenTypeIsSet(TokenType.WorksheetNameContent))
                {
                    isShiftedSheet = isExternal == false && token.Value.Replace("''", "'").Equals(wsName, StringComparison.OrdinalIgnoreCase);
                }

                if (token.TokenTypeIsSet(TokenType.CellAddress) || token.TokenTypeIsSet(TokenType.FullRowAddress))
                {
                    sb.Append(TranslateRow(token.Value, isShiftedSheet, rowTo, rows, newRow - sourceRowBeforeInsert));
                }
                else if (token.TokenTypeIsSet(TokenType.Operator) && token.Value == FormulaParsing.Excel.Operators.Operator.IntersectIndicator)
                {
                    sb.Append(' ');
                }
                else
                {
                    sb.Append(token.Value);
                }
            }
            return sb.ToString();
        }

        /// <summary>
        /// Moves the row of a single cell (A1, $A1) or full row (1) reference. Absolute rows are returned unchanged.
        /// </summary>
        private static string TranslateRow(string address, bool isShiftedSheet, int rowTo, int rows, int offset)
        {
            var ix = address.Length;
            while (ix > 0 && address[ix - 1] >= '0' && address[ix - 1] <= '9') ix--;
            if (ix == address.Length || (ix > 0 && address[ix - 1] == '$')) return address;

            var row = int.Parse(address.Substring(ix), CultureInfo.InvariantCulture);
            if (isShiftedSheet && row > rowTo) row -= rows;     // Back to the row before the insert

            row += offset;
            return row < 1 || row > ExcelPackage.MaxRows ? "#REF!" : address.Substring(0, ix) + row.ToString(CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Returns the parts of <paramref name="address"/> that intersect the source row, as column spans,
        /// leaving out the parts where <paramref name="address"/> already covers all the new rows.
        /// </summary>
        private static List<ExcelAddressBase> GetColumnSpansToCopy(ExcelAddressBase address, int rowFrom, int rowTo, int sourceRow)
        {
            var spans = new List<ExcelAddressBase>();
            var areas = address.GetAllAddresses();
            foreach (var a in areas)
            {
                if (a._fromRow > sourceRow || a._toRow < sourceRow) continue;          // Not on the source row
                // Already covers the new rows. This can be another area, as one ending directly above the insert is extended by it.
                if (areas.Any(c => c._fromRow <= rowFrom && c._toRow >= rowTo && c._fromCol <= a._fromCol && c._toCol >= a._toCol)) continue;
                spans.Add(new ExcelAddressBase(rowFrom, a._fromCol, rowTo, a._toCol));
            }
            return spans;
        }

        /// <summary>
        /// Adds <paramref name="newParts"/> to <paramref name="address"/>. A part directly below or above an existing part
        /// with the same columns is merged into it, so A2:A4 plus A5:A6 gives A2:A6 rather than A2:A4,A5:A6.
        /// The existing parts keep their order, so the top-left cell that relative formulas are anchored to does not change.
        /// If the rule has a formula and the new parts are above all existing parts, the topmost part is placed first, see <see cref="TryMoveRuleFormula"/>.
        /// </summary>
        private static string AddAddressParts(ExcelAddressBase address, List<ExcelAddressBase> newParts, bool hasFormula)
        {
            var parts = new List<ExcelAddressBase>(address.GetAllAddresses());
            var topRow = GetTopRow(address);
            foreach (var np in newParts)
            {
                var merged = false;
                for (var i = 0; i < parts.Count; i++)
                {
                    var p = parts[i];
                    if (p._fromCol != np._fromCol || p._toCol != np._toCol) continue;
                    if (p._toRow + 1 == np._fromRow)
                    {
                        parts[i] = new ExcelAddressBase(p._fromRow, p._fromCol, np._toRow, p._toCol);
                        merged = true;
                        break;
                    }
                    if (np._toRow + 1 == p._fromRow && (i > 0 || np._fromRow < topRow))
                    {
                        // Extending the first part upwards moves the anchor cell of relative formulas, so only do it if the formula is moved as well.
                        parts[i] = new ExcelAddressBase(np._fromRow, p._fromCol, p._toRow, p._toCol);
                        merged = true;
                        break;
                    }
                }
                if (merged == false)
                {
                    parts.Add(np);
                }
            }
            if (hasFormula && newParts[0]._fromRow < topRow)
            {
                parts = parts.OrderBy(x => x._fromRow).ThenBy(x => x._fromCol).ToList();
            }
            return string.Join(",", parts.Select(x => x.Address));
        }

        private static int GetTopRow(ExcelAddressBase address)
        {
            return address.GetAllAddresses().Min(x => x._fromRow);
        }

        /// <summary>
        /// Excel reads the relative references of a rule from its topmost row, so if the new rows are above it the formula is moved there.
        /// Returns false if a reference would end up outside the worksheet.
        /// </summary>
        private static bool TryMoveRuleFormula(ExcelWorksheet ws, ExcelAddressBase address, string formula, int rowFrom, out string movedFormula)
        {
            movedFormula = formula;
            var topRow = GetTopRow(address);
            if (string.IsNullOrEmpty(formula) || rowFrom >= topRow) return true;

            // With MaxRows as the last inserted row no reference is moved back to before the insert, so all relative rows move by rowFrom - topRow.
            movedFormula = GetFormulaForInsertedRow(SourceCodeTokenizer.Default.Tokenize(formula), ws.Name, 1, ExcelPackage.MaxRows, topRow, rowFrom);
            return movedFormula.Contains("#REF!") == false || formula.Contains("#REF!");
        }

        private static void CopyDataValidationsFromRow(ExcelWorksheet ws, int rowFrom, int rowTo, int sourceRow)
        {
            var dvs = ws.DataValidations;
            // Validations ending directly above the insert have been extended to the new rows, but the range dictionary only shifts.
            // Add the new rows to it, so they are not seen as free below. Merge leaves rows that are already covered as they are.
            foreach (ExcelDataValidation dv in dvs)
            {
                if (dv.Address == null) continue;
                foreach (var a in dv.Address.GetAllAddresses())
                {
                    if (a._fromRow <= rowFrom && a._toRow >= rowTo)
                    {
                        dvs._validationsRD.Merge(rowFrom, a._fromCol, rowTo, a._toCol, dv);
                    }
                }
            }

            // ToList: changing an address must not affect the enumeration.
            foreach (ExcelDataValidation dv in dvs.ToList())
            {
                if (dv.Address == null) continue;
                var spans = GetColumnSpansToCopy(dv.Address, rowFrom, rowTo, sourceRow);
                var newParts = new List<ExcelAddressBase>();
                foreach (var span in spans)
                {
                    // Only one data validation is allowed per cell. Columns where the new rows already have one are left as they are.
                    for (var col = span._fromCol; col <= span._toCol; col++)
                    {
                        var start = col;
                        while (col <= span._toCol && dvs._validationsRD.Exists(rowFrom, col, rowTo, col) == false)
                        {
                            col++;
                        }
                        if (col > start)
                        {
                            newParts.Add(new ExcelAddressBase(rowFrom, start, rowTo, col - 1));
                        }
                    }
                }
                if (newParts.Count == 0) continue;

                dvs.GetFormulas(dv, out IExcelDataValidationFormula formula, out IExcelDataValidationFormula formula2);
                if (TryMoveRuleFormula(ws, dv.Address, formula?.ExcelFormula, rowFrom, out var movedFormula) == false ||
                    TryMoveRuleFormula(ws, dv.Address, formula2?.ExcelFormula, rowFrom, out var movedFormula2) == false) continue;

                foreach (var p in newParts)
                {
                    dvs._validationsRD.Add(p._fromRow, p._fromCol, p._toRow, p._toCol, dv);
                }
                var newAddress = new ExcelAddressBase(AddAddressParts(dv.Address, newParts, string.IsNullOrEmpty(formula?.ExcelFormula) == false || string.IsNullOrEmpty(formula2?.ExcelFormula) == false));
                dvs.dvQuadTree.UpdateAddress(dv.Address, newAddress, dv);
                dv.SetAddress(newAddress.Address);
                // Only set changed formulas. A validation with a value or a list of values has no formula.
                if (formula?.ExcelFormula != movedFormula) formula.ExcelFormula = movedFormula;
                if (formula2?.ExcelFormula != movedFormula2) formula2.ExcelFormula = movedFormula2;
            }
        }

        private static void CopyConditionalFormattingFromRow(ExcelWorksheet ws, int rowFrom, int rowTo, int sourceRow)
        {
            foreach (var cf in ws.ConditionalFormatting.ToList())
            {
                var cfr = (ExcelConditionalFormattingRule)cf;
                if (cfr.Address == null) continue;
                var spans = GetColumnSpansToCopy(cfr.Address, rowFrom, rowTo, sourceRow);
                if (spans.Count == 0) continue;

                var formula = cfr.Formula;
                var formula2 = cfr.Formula2;
                if (TryMoveRuleFormula(ws, cfr.Address, formula, rowFrom, out var movedFormula) == false ||
                    TryMoveRuleFormula(ws, cfr.Address, formula2, rowFrom, out var movedFormula2) == false) continue;

                // The field, as the Formula property of text rules is null if they compare with a fixed text.
                cfr.Address = new ExcelAddress(AddAddressParts(cfr.Address, spans, string.IsNullOrEmpty(cfr._formula) == false));
                // Some rules create their formula from the address. Leave those that were updated when the address was set.
                if (cfr.Formula == formula && formula != movedFormula) cfr.Formula = movedFormula;
                if (cfr.Formula2 == formula2 && formula2 != movedFormula2) cfr.Formula2 = movedFormula2;
                cfr.Tokens = null;      // Cached from the previous formula
            }
        }

        private static void ExtendAutoFilterFromRow(ExcelWorksheet ws, int rowFrom, int rowTo, int sourceRow)
        {
            var af = ws.AutoFilter.Address;
            if (af == null) return;
            // Inserting inside the filter already extends it. Only extend when appending directly below it.
            if (af._toRow + 1 == rowFrom && af._fromRow < sourceRow && af._toRow >= sourceRow)
            {
                ws.AutoFilter.Address = new ExcelAddressBase(af._fromRow, af._fromCol, rowTo, af._toCol);

                // Excel stores the range of the filter in a hidden name as well, and the two must match.
                if (ws.Names.ContainsKey(FilterDatabaseName))
                {
                    // Set the address directly: SetRange also writes values to the cells, which removes their formulas.
                    ws.Names[FilterDatabaseName].Address = ExcelCellBase.GetAddress(af._fromRow, af._fromCol, rowTo, af._toCol, true);
                }
            }
        }

        private static void CopySparklinesFromRow(ExcelWorksheet ws, int rowFrom, int rowTo, int sourceRow)
        {
            foreach (var slg in ws.SparklineGroups)
            {
                var toCopy = slg.Sparklines.Where(x => x.Cell.Row == sourceRow).ToList();
                foreach (var sl in toCopy)
                {
                    var range = sl.RangeAddress;
                    if (range == null) continue;
                    for (var row = rowFrom; row <= rowTo; row++)
                    {
                        var offset = row - sourceRow;
                        var fromRow = range._fromRow + offset;
                        var toRow = range._toRow + offset;
                        if (fromRow < 1 || toRow > ExcelPackage.MaxRows) continue;
                        var wsName = string.IsNullOrEmpty(range.WorkSheetName) ? ws.Name : range.WorkSheetName;
                        var newRange = new ExcelAddressBase(wsName, fromRow, range._fromCol, toRow, range._toCol);
                        slg.Sparklines.Add(new ExcelCellAddress(row, sl.Cell.Column), wsName, newRange);
                    }
                }
            }
        }

        private static void ExtendChartSeriesFromRow(ExcelWorksheet ws, int rowFrom, int rowTo, int sourceRow)
        {
            // A chart can be placed on another worksheet than its data, so check all of them.
            foreach (var chartWs in ws.Workbook.Worksheets)
            {
                foreach (var chart in WorksheetRangeHelper.GetCharts(chartWs.Drawings))
                {
                    if (chart.IsPivotChart) continue;   // The series of a pivot chart are controlled by the pivot table.

                    // A combo chart has one set of series per chart type.
                    foreach (var chartType in chart.PlotArea.ChartTypes)
                    {
                        foreach (var serie in chartType.Series)
                        {
                            // Only set changed addresses: the setters rewrite the series xml.
                            var series = ExtendSerieAddress(ws, chartWs, serie, serie.Series, rowFrom, rowTo, sourceRow);
                            if (series != serie.Series) serie.Series = series;
                            var xSeries = ExtendSerieAddress(ws, chartWs, serie, serie.XSeries, rowFrom, rowTo, sourceRow);
                            if (xSeries != serie.XSeries) serie.XSeries = xSeries;

                            if (serie is ExcelBubbleChartSerie bubbleSerie)
                            {
                                var bubbleSize = ExtendSerieAddress(ws, chartWs, serie, bubbleSerie.BubbleSize, rowFrom, rowTo, sourceRow);
                                if (bubbleSize != bubbleSerie.BubbleSize) bubbleSerie.BubbleSize = bubbleSize;
                            }
                        }
                    }
                }
            }
        }

        private static string ExtendSerieAddress(ExcelWorksheet ws, ExcelWorksheet chartWs, ExcelChartSerie serie, string address, int rowFrom, int rowTo, int sourceRow)
        {
            if (string.IsNullOrEmpty(address)) return address;
            var unwrapped = ExcelAddressBase.RemoveEnclosingParentheses(address.Trim());
            if (ExcelCellBase.IsValidAddress(unwrapped) == false) return address;

            var a = new ExcelAddressBase(unwrapped);
            if (a.Addresses != null && a.Addresses.Count > 1) return address;
            if (a.IsExternal) return address;
            // An address without a worksheet refers to the worksheet of the chart.
            var wsName = string.IsNullOrEmpty(a.WorkSheetName) ? chartWs.Name : a.WorkSheetName;
            if (wsName.Equals(ws.Name, StringComparison.OrdinalIgnoreCase) == false) return address;

            // Only extend vertical series (one column) that contain the source row and end directly above the new rows.
            if (a._fromCol != a._toCol) return address;
            if (a._toRow + 1 != rowFrom || a._fromRow > sourceRow || a._toRow < sourceRow) return address;

            // AddRow with extendIfLastRow keeps the $ markers of the original address.
            var extended = a.AddRow(rowFrom, rowTo - rowFrom + 1, false, true, true);
            return serie.ToChartFormula(extended);
        }

        private static void CopyFromStyleRow(ExcelWorksheet ws, int rowFrom, int rows, int copyStylesFromRow)
        {
            if (copyStylesFromRow >= rowFrom) copyStylesFromRow += rows;

            //Copy style from style row
            using (var cseS = new CellStoreEnumerator<ExcelValue>(ws._values, copyStylesFromRow, 0, copyStylesFromRow, ExcelPackage.MaxColumns))
            {
                while (cseS.Next())
                {
                    if (cseS.Value._styleId == 0) continue;
                    for (var r = 0; r < rows; r++)
                    {
                        ws.SetStyleInner(rowFrom + r, cseS.Column, cseS.Value._styleId);
                    }
                }
            }

            //Copy outline
            var styleRowOutlineLevel = ws.Row(copyStylesFromRow).OutlineLevel;
            for (var r = rowFrom; r < rowFrom + rows; r++)
            {
                ws.Row(r).OutlineLevel = styleRowOutlineLevel;
            }
        }
        private static void InsertTableColumns(int columnFrom, int columns, ExcelTable tbl)
        {
            var node = tbl.Columns[0].TopNode.ParentNode;
            var ix = columnFrom - tbl.Address.Start.Column - 1;
            var insPos = node.ChildNodes[ix];
            ix += 2;
            for (int i = 0; i < columns; i++)
            {
                var name =
                    tbl.Columns.GetUniqueName(string.Format("Column{0}",
                        (ix++).ToString(CultureInfo.InvariantCulture)));
                XmlElement tableColumn =
                    (XmlElement)tbl.TableXml.CreateNode(XmlNodeType.Element, "tableColumn", ExcelPackage.schemaMain);
                tableColumn.SetAttribute("id", (tbl.Columns.Count + i + 1).ToString(CultureInfo.InvariantCulture));
                tableColumn.SetAttribute("name", name);
                insPos = node.InsertAfter(tableColumn, insPos);
            } //Create tbl Column
            tbl._cols = new ExcelTableColumnCollection(tbl);
        }

    }
    #endregion
}
