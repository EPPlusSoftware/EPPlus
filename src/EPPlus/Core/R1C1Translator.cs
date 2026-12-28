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
using OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using System;
using System.Collections.Generic;
using System.Linq;

namespace OfficeOpenXml.Core
{
    /// <summary>
    /// Translate addresses between the R1C1 and A1 notation
    /// </summary>
    public static class R1C1Translator
    {
        private struct R1C1
        {
            public bool hasRow;
            public bool hasCol;
            public int Row;
            public int Col ;
            public int RowOffset;
            public int ColOffset;
        }
        /// <summary>
        /// Translate addresses in a formula from R1C1 to A1
        /// </summary>
        /// <param name="formula">The formula</param>
        /// <param name="row">The row of the cell to calculate from</param>
        /// <param name="col">The column of the cell to calculate from</param>
        /// <param name="rollIfOverflow">If row or col exceeds the maximum value the row/col will start over from 1</param>
        /// <returns>The formula in A1 notation</returns>
        public static string FromR1C1Formula(string formula, int row, int col, bool rollIfOverflow=false)
        {
            var tokens = SourceCodeTokenizer.R1C1.Tokenize(formula);
            for(var ix = 0; ix < tokens.Count; ix++)
            {
                var token = tokens[ix];
                if (token.TokenTypeIsSet(TokenType.ExcelAddress) || token.TokenTypeIsSet(TokenType.ExcelAddressR1C1) || token.TokenTypeIsSet(TokenType.CellAddress))
                {
                    var part = FromR1C1(token.Value, row, col, rollIfOverflow);
                    if (ix+2 <tokens.Count && tokens[ix+1].TokenType==TokenType.Operator && tokens[ix+1].Value==":" && IsFullRowOrColumn(part))
                    {
                        part = part.Substring(0, part.IndexOf(":"));
                        tokens[ix] = tokens[ix].CloneWithNewValue(part);
                        part = FromR1C1(tokens[ix + 2].Value, row, col);
                        if (IsFullRowOrColumn(part))
                        {
                            part = part.Substring(0, part.IndexOf(":"));
                        }
                        tokens[ix + 2] = tokens[ix].CloneWithNewValue(part); 
                        ix+= 2;
                    }
                    else
                    {
                        tokens[ix] = tokens[ix].CloneWithNewValue(part);
                    }
                }

            }
            var ret = string.Join("", tokens.Select(x=>x.Value).ToArray());
            return ret;
        }

        private static bool IsFullRowOrColumn(string address)
        {
            var ixColon = address.IndexOf(":");
            if(ixColon>0)
            {
                var firstAddress = address.Substring(0, ixColon);
                var anyNumber = firstAddress.Any(x => x >= '0' && x <= '9');
                var anyAlpha = firstAddress.ToLower().Any(x => x >= 'a' && x <= 'z');
                return anyNumber != anyAlpha;
            }
            return false;
        }

        /// <summary>
        /// Translate addresses in a formula from A1 to R1C1
        /// </summary>
        /// <param name="formula">The formula</param>
        /// <param name="row">The row of the cell to calculate from</param>
        /// <param name="col">The column of the cell to calculate from</param>
        /// <returns>The formula in R1C1 notation</returns>        
        public static string ToR1C1Formula(string formula, int row, int col)
        {
            var tokens = SourceCodeTokenizer.Default.Tokenize(formula);
            return ToR1C1FromTokens(tokens, row, col);
        }

        internal static string ToR1C1FromTokens(IList<Token> tokens, int row, int col)
        {
            for (var ix = 0; ix < tokens.Count; ix++)
            {
                var token = tokens[ix];
                if (token.TokenTypeIsSet(TokenType.FullColumnAddress))
                {
                    if (tokens[ix + 1].TokenTypeIsSet(TokenType.Operator) && tokens[ix + 1].Value == ":" &&
                       tokens[ix + 2].TokenTypeIsSet(TokenType.FullColumnAddress))
                    {
                        var part = ToR1C1(new ExcelAddressBase(token.Value + ":" + tokens[ix + 2].Value), row, col);
                        tokens[ix] = tokens[ix].CloneWithNewValue(part);
                        tokens.RemoveAt(ix + 1);
                        tokens.RemoveAt(ix + 1);
                    }

                }
                else if (token.TokenTypeIsSet(TokenType.FullRowAddress))
                {
                    if (tokens[ix + 1].TokenTypeIsSet(TokenType.Operator) && tokens[ix + 1].Value == ":" &&
                       tokens[ix + 2].TokenTypeIsSet(TokenType.FullRowAddress))
                    {
                        var part = ToR1C1(new ExcelAddressBase(token.Value + ":" + tokens[ix + 2].Value), row, col);
                        tokens[ix] = tokens[ix].CloneWithNewValue(part);
                        tokens.RemoveAt(ix + 1);
                        tokens.RemoveAt(ix + 1);
                    }
                }
                else if (token.TokenTypeIsSet(TokenType.ExcelAddress) || token.TokenTypeIsSet(TokenType.ExcelAddressR1C1) || token.TokenTypeIsSet(TokenType.CellAddress))
                {
                    var part = ToR1C1(new ExcelAddressBase(token.Value), row, col);
                    tokens[ix] = tokens[ix].CloneWithNewValue(part);
                }

            }
            var ret = string.Join("", tokens.Select(x => x.Value).ToArray());
            return ret;
        }

        /// <summary>
        /// Translate an address from R1C1 to A1
        /// </summary>
        /// <param name="r1C1Address">The address</param>
        /// <param name="row">The row of the cell to calculate from</param>
        /// <param name="col">The column of the cell to calculate from</param>
        /// <param name="rollIfOverflow">If row or col exceeds the maximum value the row/col will start over from 1</param>
        /// <returns>The address in A1 notation</returns>        
        public static string FromR1C1(string r1C1Address, int row, int col, bool rollIfOverflow = false)
        {
            if (ExcelAddress.IsTableAddress(r1C1Address)) return r1C1Address;
            var addresses = ExcelAddressBase.SplitFullAddress(r1C1Address);
            var ret = "";
            foreach(var address in addresses)
            {
                ret += ExcelCellBase.GetFullAddress(address[0], address[1], FromR1C1SingleAddress(address[2], row, col, rollIfOverflow))+",";
            }
            return ret.Length==0?"":ret.Substring(0,ret.Length-1);
        }

        internal static bool TryTranslateReference(string reference, int row, int col, out string a1Address)
        {
            a1Address = null;
            var start = reference.LastIndexOf('!') + 1;
            var pos = start;
            if (!TryReadCell(reference, ref pos, row, col, out int? fromRow, out int? fromCol)) return false;

            var toRow = fromRow;
            var toCol = fromCol;
            if (pos < reference.Length)
            {
                if (reference[pos++] != ':') return false;
                if (!TryReadCell(reference, ref pos, row, col, out toRow, out toCol) || pos < reference.Length) return false;
            }

            if (fromRow.HasValue != toRow.HasValue || fromCol.HasValue != toCol.HasValue) return false;

            if (fromRow == OutsideWorksheet || toRow == OutsideWorksheet || fromCol == OutsideWorksheet || toCol == OutsideWorksheet) return true;

            a1Address = reference.Substring(0, start) + ExcelCellBase.GetAddress(
                Math.Min(fromRow ?? 1, toRow ?? 1),
                Math.Min(fromCol ?? 1, toCol ?? 1),
                Math.Max(fromRow ?? ExcelPackage.MaxRows, toRow ?? ExcelPackage.MaxRows),
                Math.Max(fromCol ?? ExcelPackage.MaxColumns, toCol ?? ExcelPackage.MaxColumns));
            return true;
        }

        private const int OutsideWorksheet = 0;

        private static bool TryReadCell(string s, ref int pos, int currentRow, int currentCol, out int? row, out int? col)
        {
            col = null;
            return TryReadPosition(s, ref pos, 'R', currentRow, ExcelPackage.MaxRows, out row) &&
                   TryReadPosition(s, ref pos, 'C', currentCol, ExcelPackage.MaxColumns, out col) &&
                   (row.HasValue || col.HasValue);
        }

        private static bool TryReadPosition(string s, ref int pos, char prefix, int current, int max, out int? position)
        {
            position = null;
            if (pos >= s.Length || char.ToUpperInvariant(s[pos]) != prefix) return true;
            pos++;

            var isRelative = pos < s.Length && s[pos] == '[';
            if (isRelative) pos++;
            var isNegative = isRelative && pos < s.Length && s[pos] == '-';
            if (isNegative || (isRelative && pos < s.Length && s[pos] == '+')) pos++;

            var firstDigit = pos;
            var number = 0;
            while (pos < s.Length && s[pos] >= '0' && s[pos] <= '9')
            {
                //Avoids overflow
                if (number <= max) number = number * 10 + (s[pos] - '0');
                pos++;
            }
            var hasNumber = pos > firstDigit;

            if (isRelative)
            {
                if (pos >= s.Length || s[pos] != ']') return false;
                pos++;
                if (number < max)
                {
                    //Excel continues from the opposite side when a relative reference passes the edge of the worksheet.
                    number = (current - 1 + (isNegative ? max - number : number)) % max + 1;
                }
                else
                {
                    number = OutsideWorksheet;
                }
            }
            else if (!hasNumber)
            {
                number = current;
            }

            position = number >= 1 && number <= max ? number : OutsideWorksheet;
            return true;
        }

        private static string FromR1C1SingleAddress(string r1C1Address, int row, int col, bool rollIfOverflow)
        {
            R1C1 firstCell = new R1C1();
            var currentCell = firstCell;
            bool isRow = false;
            bool isSecond = false;
            string num = "";
            for (int i = 0; i < r1C1Address.Length; i++)
            {
                switch (r1C1Address[i])
                {
                    case 'R':
                    case 'r':
                        currentCell.hasRow = true;
                        isRow = true;
                        break;
                    case 'C':
                    case 'c':
                        if (!string.IsNullOrEmpty(num))
                        {
                            currentCell.Row = int.Parse(num);
                            num = "";
                        }
                        currentCell.hasCol = true;
                        isRow = false;
                        break;
                    case ':':
                        if (!string.IsNullOrEmpty(num))
                        {
                            if (isRow)
                            {
                                currentCell.Row = int.Parse(num);
                            }
                            else
                            {
                                currentCell.Col = int.Parse(num);
                            }
                            num = "";
                        }
                        firstCell = currentCell;
                        currentCell = new R1C1();
                        isSecond = true;
                        isRow = false;
                        break;
                    case '[':
                        break;
                    case ']':
                        if (isRow)
                        {
                            currentCell.RowOffset = int.Parse(num);
                        }
                        else
                        {
                            currentCell.ColOffset = int.Parse(num);
                        }
                        num = "";
                        break;
                    default:
                        if ((r1C1Address[i] >= '0' && r1C1Address[i] <= '9') || r1C1Address[i] == '-' || r1C1Address[i] == '+')
                            num += r1C1Address[i];
                        else
                            return r1C1Address; //This is not a R1C1 Address. Return the address without any change.
                        break;
                }
            }
            if (!string.IsNullOrEmpty(num))
            {
                if (isRow)
                {
                    currentCell.Row = int.Parse(num);
                }
                else
                {
                    currentCell.Col = int.Parse(num);
                }
            }

            if (isSecond == false)
            {
                if (currentCell.hasRow == false || currentCell.hasCol == false)
                {
                    var cell = GetCell(currentCell, row, col, rollIfOverflow);
                    return $"{cell}:{cell}";
                }
                else
                {
                    return GetCell(currentCell, row, col, rollIfOverflow);
                }
            }
            else
            {
                var cell1 = GetCell(firstCell, row, col, rollIfOverflow);
                var cell2 = GetCell(currentCell, row, col, rollIfOverflow);
                if (cell1 == cell2)
                    return cell1;

                else
                    return $"{cell1}:{cell2}";
            }
        }

        /// <summary>
        /// Translate an address from A1 to R1C1
        /// </summary>
        /// <param name="address">The address</param>
        /// <param name="row">The row of the cell to calculate from</param>
        /// <param name="col">The column of the cell to calculate from</param>
        /// <returns>The address in R1C1 notation</returns>        
        public static string ToR1C1(ExcelAddressBase address, int row, int col)
        {
            string returnAddress;
            if(address.IsFullRow) //Full Row
            {
                if(address._fromRow==address._toRow && address._fromRowFixed == address._toRowFixed)
                {
                    returnAddress=GetCellAddress("R",address._fromRow, row, address._fromRowFixed);
                }
                else
                {
                    returnAddress = GetCellAddress("R", address._fromRow, row, address._fromRowFixed) + ":" + GetCellAddress("R", address._toRow, row, address._toRowFixed);
                }
            }
            else if(address.IsFullColumn) //Full Column
            {
                if (address._fromCol == address._toCol && address._fromColFixed == address._toColFixed)
                {
                    returnAddress = GetCellAddress("C", address._fromCol, col, address._fromColFixed);
                }
                else
                {
                    returnAddress = GetCellAddress("C", address._fromCol, col, address._fromColFixed) + ":" + GetCellAddress("C", address._toCol, col, address._toColFixed);
                }

            }
            else if(address.Table!=null)
            {
                return address.Address;
            }
            else
            {
                if (address.IsSingleCell)
                {
                    returnAddress = GetCellAddress("R", address._fromRow, row, address._fromRowFixed) + GetCellAddress("C", address._fromCol, col, address._fromColFixed);
                }
                else
                {
                    returnAddress = GetCellAddress("R", address._fromRow, row, address._fromRowFixed) + GetCellAddress("C", address._fromCol, col, address._fromColFixed) + ":" +
                           GetCellAddress("R", address._toRow, row, address._toRowFixed) + GetCellAddress("C", address._toCol, col, address._toColFixed);
                }
            }
            return ExcelAddressBase.GetFullAddress(address._wb, address._ws, returnAddress);
        }

        private static string GetCellAddress(string RC, int fromRow, int row, bool isFixed)
        {
            if (isFixed)
            {
                return $"{RC}{fromRow}";
            }
            else
            {
                if (fromRow == row)
                {
                    return RC;

                }
                else
                {
                    return $"{RC}[{fromRow - row}]";
                }
            }
        }

        private static string GetCell(R1C1 currentCell, int refRow, int refCol, bool rollIfOverflow)
        {
            string ret="";

            if (currentCell.hasCol)
            {
                if (currentCell.Col > 0)
                {
                    ret = $"${ExcelCellBase.GetColumnLetter(currentCell.Col)}";
                }
                else
                {
                    var col = refCol + currentCell.ColOffset;
                    if (col < 1 || col > ExcelPackage.MaxColumns)
                    {
                        if(rollIfOverflow)
                        {
                            if (col < 1)
                            {
                                ret = ExcelCellBase.GetColumnLetter(ExcelPackage.MaxColumns + (refCol + currentCell.ColOffset));
                            }
                            else
                            {
                                ret = ExcelCellBase.GetColumnLetter((refCol + currentCell.ColOffset) - ExcelPackage.MaxColumns);
                            }
                        }
                        else
                        {
                            return "#REF!";
                        }
                    }
                    else
                    {
                        ret = ExcelCellBase.GetColumnLetter(col);
                    }
                }
            }

            if (currentCell.hasRow)
            {
                if (currentCell.Row > 0)
                {
                    ret += $"${currentCell.Row}";
                }
                else
                {
                    var row = refRow + currentCell.RowOffset;
                    if (row < 1 || row > ExcelPackage.MaxRows)
                    {
                        if (rollIfOverflow)
                        {
                            if (row < 1)
                            {
                                ret += (ExcelPackage.MaxRows + row).ToString();
                            }
                            else
                            {
                                ret += (row - ExcelPackage.MaxRows).ToString();
                            }
                        }
                        else
                        {
                            return "#REF!";
                        }
                    }
                    else
                    {
                        ret += row.ToString();
                    }

                }
            }
            return ret;
        }
    }
}
