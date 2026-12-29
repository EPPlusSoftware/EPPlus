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
using System;
using System.Collections.Generic;
using System.Text;

namespace OfficeOpenXml
{
    /// <summary>
    /// Tells how cells should be shifted in a delete operation
    /// </summary>
    public enum eShiftTypeDelete
    {
        /// <summary>
        /// Cells in the range are shifted to the left
        /// </summary>
        Left,
        /// <summary>
        /// Cells in the range are shifted upwards
        /// </summary>
        Up,
        /// <summary>
        /// The range for the entire row is used in the shift operation
        /// </summary>
        EntireRow,
        /// <summary>
        /// The range for the entire column is used in the shift operation
        /// </summary>
        EntireColumn
    }
    /// <summary>
    /// Tells how cells should be shifted in a insert operation
    /// </summary>
    public enum eShiftTypeInsert
    {
        /// <summary>
        /// Cells in the range are shifted to the right
        /// </summary>
        Right,
        /// <summary>
        /// Cells in the range are shifted downwards
        /// </summary>
        Down,
        /// <summary>   
        /// The range for the entire row is used in the shift operation
        /// </summary>
        EntireRow,
        /// <summary>
        /// The range for the entire column is used in the shift operation
        /// </summary>
        EntireColumn
    }
    /// <summary>
    /// What to copy from the source row to the new rows when inserting rows with
    /// <see cref="ExcelWorksheet.InsertRow(int, int, int, eRowCopySettings)"/>.
    /// The values can be combined.
    /// </summary>
    [Flags]
    public enum eRowCopySettings
    {
        /// <summary>
        /// Nothing is copied from the source row.
        /// </summary>
        None = 0,
        /// <summary>
        /// Cell styles and the row outline level are copied. This is what
        /// <see cref="ExcelWorksheet.InsertRow(int, int, int)"/> copies.
        /// </summary>
        Styles = 1,
        /// <summary>
        /// Data validations that cover cells in the source row are extended to cover the same columns in the new rows.
        /// Cells in the new rows that already have a data validation are left as they are.
        /// </summary>
        DataValidations = 2,
        /// <summary>
        /// Conditional formatting rules that cover cells in the source row are extended to cover the same columns in the new rows.
        /// </summary>
        ConditionalFormatting = 4,
        /// <summary>
        /// Cell formulas in the source row are copied to the new rows. Relative references are adjusted to the new row, like a copy in Excel.
        /// Dynamic array formulas are copied from their first cell and formulas using implicit intersection keep using it.
        /// Legacy array formulas (Ctrl+Shift+Enter) are not copied.
        /// Calculate after copying dynamic array formulas, to get their values and output ranges.
        /// </summary>
        Formulas = 8,
        /// <summary>
        /// If the source row is inside the worksheet's auto filter and the new rows are inserted directly below the filter, the filter is extended to include them.
        /// </summary>
        AutoFilter = 16,
        /// <summary>
        /// Sparklines placed in the source row are copied to the new rows, with their data ranges moved to the new row.
        /// </summary>
        Sparklines = 32,
        /// <summary>
        /// Chart series ranges on this worksheet that include the source row and end on the row directly above the new rows are extended to include them.
        /// This includes charts placed on other worksheets, but not pivot charts.
        /// </summary>
        ChartSeries = 64,
        /// <summary>
        /// Everything except <see cref="Styles"/>.
        /// </summary>
        AllExceptStyles = DataValidations | ConditionalFormatting | Formulas | AutoFilter | Sparklines | ChartSeries,
        /// <summary>
        /// Everything.
        /// </summary>
        All = Styles | AllExceptStyles
    }
    /// <summary>
    /// Algorithm for password hash
    /// </summary>
    internal enum eProtectedRangeAlgorithm
    {
        /// <summary>
        /// Specifies that the MD2 algorithm, as defined by RFC 1319, shall be used.
        /// </summary>
        MD2,
        /// <summary>
        /// Specifies that the MD4 algorithm, as defined by RFC 1319, shall be used.
        /// </summary>
        MD4,
        /// <summary>
        /// Specifies that the MD5 algorithm, as defined by RFC 1319, shall be used.
        /// </summary>
        MD5,
        /// <summary>
        /// Specifies that the RIPEMD-128 algorithm, as defined by RFC 1319, shall be used.
        /// </summary>
        RIPEMD128,
        /// <summary>
        /// Specifies that the RIPEMD-160 algorithm, as defined by ISO/IEC10118-3:2004 shall be used.
        /// </summary>
        RIPEMD160,
        /// <summary>
        /// Specifies that the SHA-1 algorithm, as defined by ISO/IEC 10118-3:2004 shall be used.
        /// </summary>
        SHA1,
        /// <summary>
        /// Specifies that the SHA-256 algorithm, as defined by ISO/IEC10118-3:2004 shall be used.
        /// </summary>
        SHA256,
        /// <summary>
        /// Specifies that the SHA-384 algorithm, as defined by ISO/IEC 10118-3:2004 shall be used.
        /// </summary>
        SHA384,
        /// <summary>
        /// Specifies that the SHA-512 algorithm, as defined by ISO/IEC10118-3:2004 shall be used.
        /// </summary>
        SHA512,
        /// <summary>
        /// Specifies that the WHIRLPOOL algorithm, as defined by ISO/IEC 10118-3:2004 shall be used.
        /// </summary>
        WHIRLPOOL
    }
    /// <summary>
    /// Maps to DotNetZips CompressionLevel enum
    /// </summary>
    public enum CompressionLevel
    {
        /// <summary>
        /// IndentLevel 0, no compression
        /// </summary>
        Level0 = 0,
        /// <summary>
        /// No compression
        /// </summary>
        None = 0,
        /// <summary>
        /// IndentLevel 1, Best speed
        /// </summary>
        Level1 = 1,
        /// <summary>
        /// 
        /// </summary>
        BestSpeed = 1,
        /// <summary>
        /// IndentLevel 2
        /// </summary>
        Level2 = 2,
        /// <summary>
        /// IndentLevel 3
        /// </summary>
        Level3 = 3,
        /// <summary>
        /// IndentLevel 4
        /// </summary>
        Level4 = 4,
        /// <summary>
        /// IndentLevel 5
        /// </summary>
        Level5 = 5,
        /// <summary>
        /// IndentLevel 6
        /// </summary>
        Level6 = 6,
        /// <summary>
        /// Default, IndentLevel 6
        /// </summary>
        Default = 6,
        /// <summary>
        /// IndentLevel 7
        /// </summary>
        Level7 = 7,
        /// <summary>
        /// IndentLevel 8
        /// </summary>
        Level8 = 8,
        /// <summary>
        /// IndentLevel 9
        /// </summary>
        BestCompression = 9,
        /// <summary>
        /// Best compression, IndentLevel 9
        /// </summary>
        Level9 = 9,
    }
    /// <summary>
    /// The position of the pane.
    /// </summary>
    public enum ePanePosition
    {
        /// <summary>
        /// Bottom Left Pane.
        /// Used when worksheet view has both vertical and horizontal splits.
        /// Also used when the worksheet is horizontally split only, specifying this is the bottom pane.
        /// </summary>
        BottomLeft,
        /// <summary>
        /// Bottom Right Pane. 
        /// This property is only used when the worksheet has both vertical and horizontal splits.
        /// </summary>
        BottomRight,
        /// <summary>
        /// Top Left Pane.
        /// Used when worksheet view has both vertical and horizontal splits.
        /// Also used when the worksheet is horizontally split only, specifying this is the top pane.
        /// </summary>
        TopLeft,
        /// <summary>
        /// Top Right Pane
        /// Used when the worksheet view has both vertical and horizontal splits.
        /// Also used when the worksheet is vertically split only, specifying this is the right pane.
        /// </summary>
        TopRight
    }
    /// <summary>
    /// The state of the pane.
    /// </summary>
    public enum ePaneState
    {
        /// <summary>
        /// Panes are frozen, but were not split being frozen.In this state, when the panes are unfrozen again, a single pane results, with no split. In this state, the split bars are not adjustable.
        /// </summary>
        Frozen,
        /// <summary>
        /// Frozen Split
        /// Panes are frozen and were split before being frozen. In this state, when the panes are unfrozen again, the split remains, but is adjustable.
        /// </summary>
        FrozenSplit,
        /// <summary>
        /// Panes are split, but not frozen.In this state, the split bars are adjustable by the user.
        /// </summary>
        Split
    }
    /// <summary>
    /// Obsolete: Specified the license EPPlus is used in versions prior to EPPlus 8.
    /// License type must be specified in order to use the library
    /// <seealso cref="ExcelPackage.LicenseContext"/>
    /// </summary>
    [Obsolete("Used in versions prior to EPPlus 8. Will be removed in coming versions.")]
    public enum LicenseContext
    {
        /// <summary>
        /// You comply with the Polyform Non Commercial License.
        /// See https://polyformproject.org/licenses/noncommercial/1.0.0/
        /// </summary>
        NonCommercial = 0,
        /// <summary>
        /// You have a commercial license purchased at https://epplussoftware.com/licenseoverview
        /// </summary>
        Commercial = 1
    }
    /// <summary>
    ///  Represents the visible state of the workbook window.
    /// </summary>
    public enum eWorkbookVisibility
    {
        /// <summary>
        /// The workbook window is hidden, but can be shown by the user via the user interface.
        /// </summary>
        Hidden,
        /// <summary>
        /// The workbook window is hidden and cannot be shown in the user interface. This state is only available programmatically.
        /// </summary>
        VeryHidden,
        /// <summary>
        /// The workbook window is visible.
        /// </summary>
        Visible
    }
}
