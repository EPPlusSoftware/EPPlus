/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  05/14/2024         EPPlus Software AB       Initial release EPPlus 7
 *************************************************************************************************/
using OfficeOpenXml.Core.CellStore;
using OfficeOpenXml.Filter;
using OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using OfficeOpenXml.FormulaParsing.Ranges;
using OfficeOpenXml.Utils;
using OfficeOpenXml.Utils.TypeConversion;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OfficeOpenXml.FormulaParsing
{
    internal class ArrayFormulaOutput
    {
        internal static void FillArrayFromRangeInfo(RpnFormula f, IRangeInfo array, RangeHashset rd, RpnOptimizedDependencyChain depChain)
        {
            var nr = array.Size.NumberOfRows;
            var nc = array.Size.NumberOfCols;
            var ws = f._ws;
            var sf = ws._sharedFormulas[f._arrayIndex];
            var sr = sf.StartRow;
            var sc = sf.StartCol;
            var rows = sf.EndRow - sf.StartRow + 1;
            var cols = sf.EndCol - sf.StartCol + 1;
            var wsIx = ws.IndexInList;

            // Determine physical boundary and default value for virtual rows
            var virtualImr = array as InMemoryRange;
            var hasVirtual = virtualImr != null && virtualImr.HasVirtualRows;
            var physicalRowLimit = hasVirtual ? Math.Min(rows, virtualImr.PhysicalRows) : rows;

            // Phase 1: Physical rows - read actual cell values via GetOffset
            for (int r = 0; r < physicalRowLimit; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    var row = sr + r;
                    var col = sc + c;
                    if (r < nr && c < nc)
                    {
                        var val = array.GetOffset(r, c);
                        if (ConvertUtil.IsNumeric(val) && val is double dbl && dbl == 0d)
                        {
                            val = 0d;
                        }
                        ws.SetValueInner(row, col, val ?? 0D);
                    }
                    else
                    {
                        ws.SetValueInner(row, col, ErrorValues.NAError);
                    }
                    var id = ExcelCellBase.GetCellId(wsIx, row, col);
                    depChain.processedCells.Add(id);
                }
            }

            // Phase 2: Virtual rows - write pre-computed default value directly
            if (hasVirtual && physicalRowLimit < rows)
            {
                var defaultVal = virtualImr.VirtualDefaultValue ?? 0D;
                if (ConvertUtil.IsNumeric(defaultVal) && defaultVal is double dblDefault && dblDefault == 0d)
                {
                    defaultVal = 0d;
                }
                for (int r = physicalRowLimit; r < rows; r++)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        var row = sr + r;
                        var col = sc + c;
                        if (r < nr && c < nc)
                        {
                            ws.SetValueInner(row, col, defaultVal);
                        }
                        else
                        {
                            ws.SetValueInner(row, col, ErrorValues.NAError);
                        }
                        var id = ExcelCellBase.GetCellId(wsIx, row, col);
                        depChain.processedCells.Add(id);
                    }
                }
            }

            var formulaAddress = new FormulaRangeAddress(depChain._parsingContext) { WorksheetIx = wsIx, FromRow = sr, ToRow = sf.EndRow, FromCol = sc, ToCol = sf.EndCol };
            rd.Merge(ref formulaAddress);
        }

        private static bool HasSpill(ExcelWorksheet ws, int fIx, int startRow, int startColumn, int rows, short columns, out int rowOff, out int colOff)
        {
            for (int r = startRow; r < startRow + rows; r++)
            {
                for (int c = startColumn; c < startColumn + columns; c++)
                {
                    if (r == startRow && c == startColumn) continue;
                    object f = -1;
                    if (fIx != -1 && ws._formulas.Exists(r, c, ref f) && f != null)
                    {
                        if (f is int intfIx && intfIx == fIx)
                        {
                            continue;
                        }
                        rowOff = startRow - r;
                        colOff = startColumn - c;
                        return true;
                    }
                    else
                    {
                        var v = ws.GetValueInner(r, c);
                        if (v != null)
                        {
                            rowOff = r - startRow;
                            colOff = c - startColumn;
                            return true;
                        }
                    }
                }
            }
            rowOff = colOff = 0;
            return false;
        }
        internal static SimpleAddress[] FillDynamicArrayFromRangeInfo(RpnFormula f, IRangeInfo array, RangeHashset rd, RpnOptimizedDependencyChain depChain)
        {
            var nr = array.Size.NumberOfRows;
            var nc = array.Size.NumberOfCols;
            var ws = f._ws;
            var startRow = f._row;
            var startCol = f._column;
            var wsIx = ws.IndexInList;

            f._flags |= FormulaFlags.IsDynamic;
            var md = depChain._parsingContext.Package.Workbook.Metadata;
            //d.GetDynamicArrayIndex(out int cm);
            md.GetDynamicArrayId(out uint cm);
            var metaData = f._ws._metadataStore.GetValue(startRow, startCol);
            metaData.cm = cm;

            f._ws._metadataStore.SetValue(f._row, f._column, metaData);

            if (HasSpill(ws, f._arrayIndex, startRow, startCol, nr, nc, out int rowOff, out int colOff))
            {
                if (f._arrayIndex == -1)
                {
                    f._ws.Cells[startRow, startCol, startRow, startCol].CreateArrayFormula(f._formula);
                    ws.SetValueInner(startRow, startCol, new ExcelSpillErrorValue(rowOff, colOff));
                    return null;
                }
                else
                {
                    var sf = ws._sharedFormulas[f._arrayIndex];
                    CleanupSharedFormulaValues(f, ws, sf, startRow, startCol);
                    ws.SetValueInner(startRow, startCol, new ExcelSpillErrorValue(rowOff, colOff));
                    if (sf.EndRow == startRow && sf.EndCol == startCol) return null;
                    var clearedRange = new SimpleAddress(startRow, startCol, sf.EndRow, sf.EndCol);
                    sf.EndRow = startRow;
                    sf.EndCol = startCol;
                    return new SimpleAddress[] { clearedRange };
                }
            }
            SimpleAddress[] dirtyRange;
            if (f._arrayIndex == -1)
            {
                var endRow = startRow + array.Size.NumberOfRows - 1;
                var endCol = f._column + array.Size.NumberOfCols - 1;
                f._ws.Cells[startRow, startCol, endRow, endCol].CreateArrayFormula(f._formula);
                f._arrayIndex = f._ws.GetMaxShareFunctionIndex(true) - 1;
                dirtyRange = GetDirtyRange(startRow, startCol, endRow, endCol, startRow, startCol);
            }
            else
            {
                var sf = ws._sharedFormulas[f._arrayIndex];
                var endRow = sf.StartRow + nr - 1;
                var endCol = sf.StartCol + nc - 1;
                dirtyRange = GetDirtyRange(startRow, startCol, endRow, endCol, sf.EndRow, sf.EndCol);
                CleanupSharedFormulaValues(f, ws, sf, endRow, endCol);
                sf.EndRow = endRow;
                sf.EndCol = endCol;

            }
            FillArrayFromRangeInfo(f, array, rd, depChain);
            return dirtyRange;
        }
        internal static SimpleAddress[] FillDynamicArraySingleValue(RpnFormula f, CompileResult result, RangeHashset rd, RpnOptimizedDependencyChain depChain)
        {
            var ws = f._ws;
            var startRow = f._row;
            var startCol = f._column;
            var wsIx = ws.IndexInList;

            f._flags |= FormulaFlags.IsDynamic;
            var md = depChain._parsingContext.Package.Workbook.Metadata;
            //md.GetDynamicArrayIndex(out int cm);
            md.GetDynamicArrayId(out uint cmId);
            var metaData = f._ws._metadataStore.GetValue(startRow, startCol);
            metaData.cm = cmId;

            f._ws._metadataStore.SetValue(f._row, f._column, metaData);

            SimpleAddress[] dirtyRange;
            if (f._arrayIndex == -1)
            {
                f._ws.Cells[startRow, startCol, startRow, startCol].CreateArrayFormula(f._formula);
                f._arrayIndex = f._ws.GetMaxShareFunctionIndex(true) - 1;
                dirtyRange = null;
            }
            else
            {
                var sf = ws._sharedFormulas[f._arrayIndex];
                dirtyRange = GetDirtyRange(startRow, startCol, startRow, startCol, sf.EndRow, sf.EndCol);
                CleanupSharedFormulaValues(f, ws, sf, startRow, startCol);
                sf.EndRow = startRow;
                sf.EndCol = startCol;
            }
            f._ws.SetValueInner(startRow, startCol, result.ResultValue ?? 0D);
            return dirtyRange;
        }

        private static void CleanupSharedFormulaValues(RpnFormula f, ExcelWorksheet ws, SharedFormula sf, int endRow, int endCol)
        {
            if (endRow < sf.EndRow)
            {
                ClearDynamicFormulaIndex(ws, endRow + 1, sf.StartCol, sf.EndRow, sf.EndCol);
                //clearValues
            }
            else if (endRow > sf.EndRow)
            {
                SetDynamicFormulaIndex(ws, sf.EndRow + 1, sf.StartCol, endRow, endCol, f._arrayIndex);
            }
            if (endCol < sf.EndCol)
            {
                ClearDynamicFormulaIndex(ws, sf.StartRow, endCol + 1, sf.EndRow, sf.EndCol);
            }
            else
            {
                SetDynamicFormulaIndex(ws, sf.StartRow, sf.EndCol + 1, endRow, endCol, f._arrayIndex);
            }
        }

        private static SimpleAddress[] GetDirtyRange(int fromRow, int fromCol, int toRow, int toCol, int prevToRow = 0, int prevToCol = 0)
        {
            if (prevToRow == 0) prevToRow = fromRow;
            if (prevToCol == 0) prevToCol = fromCol;
            if (prevToRow == toRow && prevToCol == toCol)
            {
                return new SimpleAddress[0];
            }
            else if (prevToRow != toRow && prevToCol != toCol)
            {
                return new SimpleAddress[]
                {
                    new SimpleAddress(fromRow, Math.Min(prevToCol+1, toCol+1), Math.Min(prevToRow, toRow), Math.Max(prevToCol, toCol)),
                    new SimpleAddress(Math.Min(prevToRow + 1, toRow + 1), fromCol, Math.Max(prevToRow, toRow), Math.Max(prevToCol, toCol))
                };
            }
            else if (prevToRow != toRow)
            {
                return new SimpleAddress[] { new SimpleAddress(Math.Min(prevToRow + 1, toRow), fromCol, Math.Max(prevToRow, toRow), Math.Max(prevToCol, toCol)) };
            }
            else
            {
                return new SimpleAddress[] { new SimpleAddress(fromRow, Math.Min(prevToCol + 1, toCol), Math.Max(prevToRow, toRow), Math.Max(prevToCol, toCol)) };
            }
        }

        private static void ClearDynamicFormulaIndex(ExcelWorksheet ws, int fromRow, int fromCol, int toRow, int toCol)
        {
            var rows = toRow - fromRow + 1;
            var cols = toCol - fromCol + 1;
            ws._formulas.Clear(fromRow, fromCol, rows, cols);
            ws._flags.Clear(fromRow, fromCol, rows, cols);

            for (int col = fromCol; col <= toCol; col++)
            {
                for (int row = fromRow; row <= toRow; row++)
                {
                    ws.SetValueInner(row, col, null);
                }
            }
        }
        private static void SetDynamicFormulaIndex(ExcelWorksheet ws, int fromRow, int fromCol, int toRow, int toCol, int formulaIndex)
        {
            for (int col = fromCol; col <= toCol; col++)
            {
                for (int row = fromRow; row <= toRow; row++)
                {
                    ws._formulas.SetValue(row, col, formulaIndex);
                    ws._flags.SetFlagValue(row, col, true, CellFlags.ArrayFormula);
                    ws.SetValueInner(row, col, null);
                }
            }
        }
    }
}