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
using EPPlus.Export.Pdf;
using EPPlus.Export.Pdf.Resources;
using EPPlus.Export.Pdf.Settings;
using EPPlus.Graphics;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Export.PdfExport.Data;
using OfficeOpenXml.Export.PdfExport.Layout;
using OfficeOpenXml.Export.PdfExport.RowResize;
using OfficeOpenXml.Export.PdfExport.Settings;
using OfficeOpenXml.Export.PdfExport.TextMapping;
using OfficeOpenXml.Export.PdfExport.TextShaping;
using OfficeOpenXml.Utils.FileUtils;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;

namespace OfficeOpenXml.Export.PdfExport
{
    /// <summary>
    /// Collects the text/layout information required to render a workbook, a set of worksheets or a
    /// set of ranges as a PDF document.
    /// 
    /// The constructors only store the input - they do not perform any work. Call <see cref="Save(string)"/>,
    /// <see cref="Save(Stream)"/> or one of the SaveAsync methods to actually build the PDF and write it.
    /// An instance can only be saved once.
    /// </summary>
    internal partial class EPPlusToPdfWriter
    {
        internal PdfDictionaries _dictionaries = new PdfDictionaries();
        private bool _addTextForHeadings = true;
        private static bool IsFullEdition
        {
            get
            {
                return RuntimeFeatureState.GetLevel() == RuntimeFeatureLevel.Full;
            }
        }

        // Captures which "build" method to run (worksheet collection, single worksheet or range
        // collection) together with the data it needs, but NOT the destination (file/stream).
        // The build returns the finished layout. Any temporary comments/notes worksheet created while
        // building is registered in _sheetsWithTemporaryComments as soon as it exists, and is removed
        // by the Save methods, also when the build or the write fails.
        private readonly PdfRenderSettings _pageSettings;
        private readonly Func<Transform> _build;
        private readonly List<PdfWorksheet> _sheetsWithTemporaryComments = new List<PdfWorksheet>();
        private bool _isUsed;

        public EPPlusToPdfWriter() { }

        //
        // CONSTRUCTORS FOR MULTIPLE WORKSHEETS AS INPUT
        //

        public EPPlusToPdfWriter(PdfRenderSettings pageSettings, ExcelWorkbook workbook)
        {
            _pageSettings = pageSettings;
            var worksheets = workbook.Worksheets.ToArray();
            _build = () => HandleWorksheetCollection(pageSettings, worksheets);
        }

        public EPPlusToPdfWriter(PdfRenderSettings pageSettings, ExcelWorksheet[] worksheets)
        {
            _pageSettings = pageSettings;
            _build = () => HandleWorksheetCollection(pageSettings, worksheets);
        }

        public EPPlusToPdfWriter(PdfRenderSettings pageSettings, List<ExcelWorksheet> worksheets)
            : this(pageSettings, worksheets.ToArray())
        {
        }

        private Transform HandleWorksheetCollection(PdfRenderSettings pageSettings, ExcelWorksheet[] worksheets)
        {
            InitDocumentSettings(pageSettings, worksheets[0].Workbook);

            // Collect text for every worksheet.
            var pdfSheets = GetPdfWorksheets(pageSettings, worksheets);

            BuildSubsets(pageSettings);

            foreach (var pdfSheet in pdfSheets)
            {
                ShapeTextInPdfWorksheet(pageSettings, pdfSheet);
                PdfCalculateRowHeight.ResizeRowHeights(pdfSheet);
            }

            // One layout spanning all sheets and their ranges.
            return GetLayout(pageSettings, pdfSheets);
        }

        //
        // CONSTRUCTORS FOR SINGLE WORKSHEET AS INPUT
        //

        public EPPlusToPdfWriter(PdfRenderSettings pageSettings, ExcelWorksheet worksheet)
        {
            _pageSettings = pageSettings;
            _build = () => BuildPdf(pageSettings, worksheet);
        }

        private static string AddAdditionalContent()
        {
            if (IsFullEdition)
                return "FullEdition";
            return "null";
        }

        private Transform BuildPdf(PdfRenderSettings pageSettings, ExcelWorksheet worksheet)
        {
            InitDocumentSettings(pageSettings, worksheet.Workbook);

            // Collect Text (GetPdfWorksheet collects into the builder via SetTextMap -> AddFont)
            var pdfSheet = GetPdfWorksheet(pageSettings, worksheet);

            // Build subsets once, then shape
            BuildSubsets(pageSettings);
            ShapeTextInPdfWorksheet(pageSettings, pdfSheet);

            // Auto-Fit Rows
            PdfCalculateRowHeight.ResizeRowHeights(pdfSheet);

            // Create Layout
            return GetLayout(pageSettings, pdfSheet);
        }

        //
        // CONSTRUCTORS FOR RANGE AS INPUT
        //

        public EPPlusToPdfWriter(PdfRenderSettings pageSettings, ExcelRangeBase range)
        {
            _pageSettings = pageSettings;
            _build = () => BuildPdfFromRange(pageSettings, range);
        }

        private Transform BuildPdfFromRange(PdfRenderSettings pageSettings, ExcelRangeBase range)
        {
            InitDocumentSettings(pageSettings, range.Worksheet.Workbook);
            var pdfSheet = GetPdfWorksheet(pageSettings, range);
            BuildSubsets(pageSettings);
            ShapeTextInPdfWorksheet(pageSettings, pdfSheet);
            PdfCalculateRowHeight.ResizeRowHeights(pdfSheet);
            return GetLayout(pageSettings, pdfSheet);
        }

        public EPPlusToPdfWriter(PdfRenderSettings pageSettings, ExcelRangeBase[] ranges)
        {
            _pageSettings = pageSettings;
            _build = () => HandleRangeCollection(pageSettings, ranges);
        }

        public EPPlusToPdfWriter(PdfRenderSettings pageSettings, List<ExcelRangeBase> ranges)
            : this(pageSettings, ranges.ToArray())
        {
        }

        private Transform HandleRangeCollection(PdfRenderSettings pageSettings, ExcelRangeBase[] ranges)
        {
            InitDocumentSettings(pageSettings, ranges[0].Worksheet.Workbook);

            var pdfSheets = GetPdfWorksheets(pageSettings, ranges);

            BuildSubsets(pageSettings);

            foreach (var pdfSheet in pdfSheets)
            {
                ShapeTextInPdfWorksheet(pageSettings, pdfSheet);
                PdfCalculateRowHeight.ResizeRowHeights(pdfSheet);
            }

            return GetLayout(pageSettings, pdfSheets);
        }

        // Document-level settings shared by all build paths: metadata/license info, default font
        // and additional content. Previously the worksheet-collection path did not set the metadata.
        private void InitDocumentSettings(PdfRenderSettings pageSettings, ExcelWorkbook workbook)
        {
            GetLicenseInfo(pageSettings, workbook);
            pageSettings.defaultFontName = workbook.ThemeManager.GetOrCreateTheme().FontScheme.MinorFont[0].Typeface;
            pageSettings.AdditionalContent = AddAdditionalContent();
        }

        //
        // SAVE - this is where the actual work happens. Every constructor above only stores the
        // input; nothing is built until one of these is called.
        //

        /// <summary>
        /// Builds the PDF and writes it to the given file.
        /// </summary>
        public void Save(string fileName)
        {
            // Validate before building, so an invalid path is reported before the (possibly long) layout build.
            var fullPath = FileHelper.ValidateOutputFilePath(fileName, nameof(fileName));
            BeginSave();
            try
            {
                var layout = _build();
                new ExcelPdf().CreatePdf(PdfDocumentSettings.From(_pageSettings), _dictionaries, layout, fullPath);
            }
            finally
            {
                DeleteTemporarySheets();
            }
        }

        /// <summary>
        /// Builds the PDF and writes it to the given stream.
        /// </summary>
        public void Save(Stream stream)
        {
            BeginSave();
            try
            {
                var layout = _build();
                new ExcelPdf().CreatePdf(PdfDocumentSettings.From(_pageSettings), _dictionaries, layout, stream);
            }
            finally
            {
                DeleteTemporarySheets();
            }
        }

        // An instance can only build once: _dictionaries, _addTextForHeadings and the page settings
        // are mutated during the build.
        private void BeginSave()
        {
            if (_build == null)
                throw new InvalidOperationException("This EPPlusToPdfWriter instance was not constructed with any input to build a PDF from.");
            if (_isUsed)
                throw new InvalidOperationException("An EPPlusToPdfWriter instance can only be saved once.");
            _isUsed = true;
        }

        // Removes the temporary comments/notes worksheets, so the source workbook isn't
        // permanently mutated by the PDF export.
        private void DeleteTemporarySheets()
        {
            foreach (var pdfSheet in _sheetsWithTemporaryComments)
            {
                if (pdfSheet.CommentsAndNotesSheet != null)
                {
                    pdfSheet.Worksheet.Workbook.Worksheets.Delete(pdfSheet.CommentsAndNotesSheet);
                    pdfSheet.CommentsAndNotesSheet = null;
                }
            }
            _sheetsWithTemporaryComments.Clear();
        }

        internal PdfCellCollection GetCellCollectionFromRange(PdfRenderSettings pageSettings, ExcelRangeBase range)
        {
            PdfWorksheet pdfSheet = GetPdfWorksheet(pageSettings, range);
            ShapeTextInPdfWorksheet(pageSettings, pdfSheet);
            return pdfSheet.Ranges[0].Map;
        }


        //Private Methods

        private void GetLicenseInfo(PdfRenderSettings pageSettings, ExcelWorkbook workbook)
        {
            pageSettings.Title = string.IsNullOrEmpty(workbook.Properties.Title)
                                 ? workbook._package.File == null
                                     ? "Untitled EPPlus Workbook"
                                     : string.IsNullOrEmpty(workbook._package.File.Name)
                                         ? "Untitled EPPlus Workbook"
                                         : workbook._package.File.Name
                                 : workbook.Properties.Title;

            pageSettings.Author = string.IsNullOrEmpty(workbook.Properties.Author)
                                  ? string.IsNullOrEmpty(ExcelPackage.License.LegalName)
                                      ? "Unnamed Author using EPPLus"
                                      : ExcelPackage.License.LegalName
                                  : workbook.Properties.Author;

            pageSettings.LicenseType = IsFullEdition
                                       ? "Commercial License"
                                       : RuntimeFeatureState.GetLevel() == RuntimeFeatureLevel.Trial
                                       ? "Trial License"
                                       : ExcelPackage.License.LicenseType == EPPlusLicenseType.NonCommercialOrganization
                                           ? "Non-Commercial License for Organization"
                                           : "Personal Non-Commercial License";

            pageSettings.LicenseHolder = string.IsNullOrEmpty(ExcelPackage.License.LegalName)
                                         ? "Unnamed License holder using EPPLus"
                                         : ExcelPackage.License.LegalName;
        }

        //Create Layout Methods

        private Transform GetLayout(PdfRenderSettings pageSettings, PdfWorksheet[] pdfSheets)
        {
            var sheetSettings = new PdfRenderSettings[pdfSheets.Length];
            for (int i = 0; i < pdfSheets.Length; i++)
                sheetSettings[i] = GetPdfSettings.GetPdfSettingsForSheet(pageSettings, pdfSheets[i].Worksheet.PrinterSettings, pdfSheets[i].Worksheet.PdfExportOverrides);
            var Layout = PdfLayout.GetLayout(sheetSettings, _dictionaries, pdfSheets);
            return Layout;
        }

        private Transform GetLayout(PdfRenderSettings pageSettings, PdfWorksheet pdfSheet)
        {
            PdfWorksheet[] pdfSheets = new PdfWorksheet[1] { pdfSheet };
            var sheetSettings = new PdfRenderSettings[1]
            {
                GetPdfSettings.GetPdfSettingsForSheet(pageSettings, pdfSheet.Worksheet.PrinterSettings, pdfSheet.Worksheet.PdfExportOverrides)
            };
            var Layout = PdfLayout.GetLayout(sheetSettings, _dictionaries, pdfSheets);
            return Layout;
        }

        // Build subsets ONCE for the whole document, after all sheets have been collected.
        // Replaces the old per-sheet pass-2 loop over _dictionaries.Fonts.
        internal void BuildSubsets(PdfRenderSettings pageSettings)
        {
            _dictionaries.BuildSubsets(pageSettings);
        }

        // Pass 3: shape one sheet using the already-built providers. Call after BuildSubsets.
        internal void ShapeTextInPdfWorksheet(PdfRenderSettings pageSettings, PdfWorksheet pdfSheet)
        {
            IterateCells(pdfSheet, cell => PdfTextShaper.ShapeText(pageSettings, _dictionaries, cell));

            if (pdfSheet.AdditionalContent != null)
                PdfTextShaper.ShapeText(pageSettings, _dictionaries, pdfSheet.AdditionalContent.content);
        }

        private void IterateCells(PdfWorksheet pdfSheet, System.Action<PdfCell> action)
        {
            foreach (var range in pdfSheet.Ranges)
            {
                for (int i = range.Map.FromRow; i <= range.Map.ToRow; i++)
                {
                    for (int j = range.Map.FromColumn; j <= range.Map.ToColumn; j++)
                    {
                        action(range.Map[i, j]);
                    }
                }
            }

            if (pdfSheet.CommentsAndNotes.Map != null)
            {
                for (int i = pdfSheet.CommentsAndNotes.Map.FromRow; i <= pdfSheet.CommentsAndNotes.Map.ToRow; i++)
                {
                    for (int j = pdfSheet.CommentsAndNotes.Map.FromColumn; j <= pdfSheet.CommentsAndNotes.Map.ToColumn; j++)
                    {
                        action(pdfSheet.CommentsAndNotes.Map[i, j]);
                    }
                }
            }
        }

        //Collect Text Methods
        private PdfWorksheet[] GetPdfWorksheets(PdfRenderSettings pageSettings, ExcelWorksheet[] worksheets)
        {
            PdfWorksheet[] pdfSheets = new PdfWorksheet[worksheets.Length];
            for (int i = 0; i < pdfSheets.Length; i++)
            {
                pdfSheets[i] = GetPdfWorksheet(pageSettings, worksheets[i]);
            }
            return pdfSheets;
        }

        internal PdfWorksheet GetPdfWorksheet(PdfRenderSettings pageSettings, ExcelWorksheet worksheet)
        {
            PdfWorksheet pdfSheet = new PdfWorksheet();
            pdfSheet.Ranges = new List<PdfRange>();
            pdfSheet.Worksheet = worksheet;
            pdfSheet.Ranges = GetRanges(pdfSheet.Worksheet);
            if (pageSettings.ShowHeadings && _addTextForHeadings) _dictionaries.AddFont(pageSettings, pdfSheet.NormalStyle.Style.Font.Name, pdfSheet.GetSubFamilyFromNormalStyle, "ABCDEFGHIJKLMNOPQRSTUVWXYZ1234567890");
            _addTextForHeadings = false;
            GetMaps(pageSettings, pdfSheet, pdfSheet.Ranges);
            GetPrintTitles(pageSettings, pdfSheet);
            GetHeaderFooter(pageSettings, pdfSheet);
            GetAdditionalContent(pageSettings, pdfSheet);
            GetCommentsAndNotes(pageSettings, pdfSheet);
            ReadDrawings(pdfSheet);
            return pdfSheet;
        }

        private PdfWorksheet GetPdfWorksheet(PdfRenderSettings pageSettings, ExcelRangeBase excelRange)
        {
            PdfWorksheet pdfSheet = new PdfWorksheet();
            pdfSheet.Ranges = new List<PdfRange>();
            pdfSheet.Worksheet = excelRange.Worksheet;
            pdfSheet.Ranges.Add(new PdfRange(excelRange, false));
            if (pageSettings.ShowHeadings && _addTextForHeadings) _dictionaries.AddFont(pageSettings, pdfSheet.NormalStyle.Style.Font.Name, pdfSheet.GetSubFamilyFromNormalStyle, "ABCDEFGHIJKLMNOPQRSTUVWXYZ1234567890");
            _addTextForHeadings = false;
            pdfSheet.Ranges[0] = GetMaps(pageSettings, pdfSheet, pdfSheet.Ranges[0]);
            GetPrintTitles(pageSettings, pdfSheet);
            GetHeaderFooter(pageSettings, pdfSheet);
            GetAdditionalContent(pageSettings, pdfSheet);
            GetCommentsAndNotes(pageSettings, pdfSheet);
            ReadDrawings(pdfSheet);
            return pdfSheet;
        }

        private PdfWorksheet[] GetPdfWorksheets(PdfRenderSettings pageSettings, ExcelRangeBase[] ranges)
        {
            // Group ranges by worksheet, preserving input order.
            var sheetOrder = new List<ExcelWorksheet>();
            var rangesBySheet = new Dictionary<ExcelWorksheet, List<ExcelRangeBase>>();
            foreach (var range in ranges)
            {
                var ws = range.Worksheet;
                if (!rangesBySheet.TryGetValue(ws, out var list))
                {
                    list = new List<ExcelRangeBase>();
                    rangesBySheet[ws] = list;
                    sheetOrder.Add(ws);
                }
                list.Add(range);
            }

            var pdfSheets = new PdfWorksheet[sheetOrder.Count];
            for (int i = 0; i < sheetOrder.Count; i++)
            {
                var ws = sheetOrder[i];
                pdfSheets[i] = GetPdfWorksheet(pageSettings, ws, rangesBySheet[ws]);
            }
            return pdfSheets;
        }

        private PdfWorksheet GetPdfWorksheet(PdfRenderSettings pageSettings, ExcelWorksheet worksheet, List<ExcelRangeBase> ranges)
        {
            PdfWorksheet pdfSheet = new PdfWorksheet();
            pdfSheet.Worksheet = worksheet;
            pdfSheet.Ranges = new List<PdfRange>();
            foreach (var range in ranges)
            {
                pdfSheet.Ranges.Add(new PdfRange(range, false));
            }

            if (pageSettings.ShowHeadings && _addTextForHeadings)
                _dictionaries.AddFont(pageSettings, pdfSheet.NormalStyle.Style.Font.Name, pdfSheet.GetSubFamilyFromNormalStyle, "ABCDEFGHIJKLMNOPQRSTUVWXYZ1234567890");
            _addTextForHeadings = false;

            GetMaps(pageSettings, pdfSheet, pdfSheet.Ranges);
            GetPrintTitles(pageSettings, pdfSheet);
            GetHeaderFooter(pageSettings, pdfSheet);
            GetAdditionalContent(pageSettings, pdfSheet);
            GetCommentsAndNotes(pageSettings, pdfSheet);
            ReadDrawings(pdfSheet);
            return pdfSheet;
        }

        private List<PdfRange> GetRanges(ExcelWorksheet worksheet)
        {
            List<PdfRange> ranges = new List<PdfRange>();
            if (worksheet.Names.ContainsKey("_xlnm.Print_Area"))
            {
                var printArea = worksheet.Names["_xlnm.Print_Area"];
                foreach (var address in printArea.GetAllAddresses())
                {
                    ranges.Add(new PdfRange(worksheet.Cells[address.Address], false));
                }
            }
            else
            {
                var range = worksheet.DimensionByVisibility;
                int toRow = range?.End.Row ?? 1;
                int toCol = range?.End.Column ?? 1;
                foreach (var drawing in worksheet.Drawings)
                {
                    drawing.GetToBounds(out int drawToRow, out _, out int drawToCol, out _);
                    if (drawToRow + 1 > toRow) toRow = drawToRow + 1;
                    if (drawToCol + 1 > toCol) toCol = drawToCol + 1;
                }
                if (toRow > ExcelPackage.MaxRows) toRow = ExcelPackage.MaxRows;
                if (toCol > ExcelPackage.MaxColumns) toCol = ExcelPackage.MaxColumns;
                var pdfRange = new PdfRange(worksheet.Cells[1, 1, toRow, toCol], true);
                pdfRange.ExtendColumns = true;
                ranges.Add(pdfRange);
            }
            return ranges;
        }

        private void GetMaps(PdfRenderSettings pageSettings, PdfWorksheet pdfSheet, List<PdfRange> ranges)
        {
            for (int i = 0; i < ranges.Count; i++)
            {
                ranges[i] = GetMaps(pageSettings, pdfSheet, ranges[i]);
            }
        }

        private PdfRange GetMaps(PdfRenderSettings pageSettings, PdfWorksheet pdfSheet, PdfRange range)
        {
            var temp = range;
            temp.Map = PdfTextMap.SetTextMap(pageSettings, _dictionaries, pdfSheet, ref temp);
            range = temp;
            return range;
        }

        private void GetPrintTitles(PdfRenderSettings pageSettings, PdfWorksheet pdfSheet)
        {
            var worksheet = pdfSheet.Worksheet;
            // Check the worksheet's _xlnm.Print_Titles defined name.
            if (worksheet.Names.ContainsKey("_xlnm.Print_Titles"))
            {
                var printTitlesName = worksheet.Names["_xlnm.Print_Titles"];
                if (printTitlesName.Addresses == null)
                {
                    pdfSheet.PrintTitleRowFrom = printTitlesName._fromRow;
                    pdfSheet.PrintTitleRowTo = printTitlesName._toRow;
                    pdfSheet.PrintTitleColFrom = printTitlesName._fromCol;
                    pdfSheet.PrintTitleColTo = printTitlesName._toCol;
                }
                else
                {
                    foreach (var address in printTitlesName.Addresses)
                    {
                        if (address._toCol >= ExcelPackage.MaxColumns)
                        {
                            pdfSheet.PrintTitleRowFrom = address._fromRow;
                            pdfSheet.PrintTitleRowTo = address._toRow;
                        }
                        else if (address._toRow >= ExcelPackage.MaxRows)
                        {
                            pdfSheet.PrintTitleColFrom = address._fromCol;
                            pdfSheet.PrintTitleColTo = address._toCol;
                        }
                    }
                }
            }
            //Check PdfPageSettings overrides
            if (pageSettings.RowsToRepeatAtTop != null)
            {
                try
                {
                    var repeatRows = new ExcelAddressBase(pageSettings.RowsToRepeatAtTop);
                    pdfSheet.PrintTitleRowFrom = repeatRows._fromRow;
                    pdfSheet.PrintTitleRowTo = repeatRows._toRow;
                }
                catch {}
            }
            if (pageSettings.ColumnsToRepeatAtLeft != null)
            {
                try
                {
                    var repeatCols = new ExcelAddressBase(pageSettings.ColumnsToRepeatAtLeft);
                    pdfSheet.PrintTitleColFrom = repeatCols._fromCol;
                    pdfSheet.PrintTitleColTo = repeatCols._toCol;
                }
                catch {}
            }
            foreach (var range in pdfSheet.Ranges)
                MarkPrintTitleCells(pdfSheet, range);
        }

        private static void MarkPrintTitleCells(PdfWorksheet pdfSheet, PdfRange range)
        {
            var map = range.Map;

            for (int row = map.FromRow; row <= map.ToRow; row++)
            {
                bool isTitleRow = pdfSheet.PrintTitleRowFrom >= 0
                               && row >= pdfSheet.PrintTitleRowFrom
                               && row <= pdfSheet.PrintTitleRowTo;

                for (int col = map.FromColumn; col <= map.ToColumn; col++)
                {
                    bool isTitleCol = pdfSheet.PrintTitleColFrom >= 0
                                   && col >= pdfSheet.PrintTitleColFrom
                                   && col <= pdfSheet.PrintTitleColTo;

                    if (!isTitleRow && !isTitleCol) continue;

                    var cell = map[row, col];
                    if (cell == null) continue;

                    if (isTitleRow) cell.IsPrintTitleRow = true;
                    if (isTitleCol) cell.IsPrintTitleCol = true;
                }
            }
        }

        private void GetAdditionalContent(PdfRenderSettings pageSettings, PdfWorksheet pdfSheet)
        {
            pdfSheet.AdditionalContent = string.IsNullOrEmpty(pageSettings.AdditionalContent) ? null : new PdfAdditionalContent(pageSettings, _dictionaries, pdfSheet.Worksheet);
        }

        private void GetHeaderFooter(PdfRenderSettings pageSettings, PdfWorksheet pdfSheet)
        {
            pdfSheet.HeaderFooters = new PdfHeaderFooterCollection(pageSettings, _dictionaries, pdfSheet, pdfSheet.Worksheet.HeaderFooter);
        }

        private void GetCommentsAndNotes(PdfRenderSettings pageSettings, PdfWorksheet pdfSheet)
        {
            if (pageSettings.CommentsAndNotes == CommentsAndNotes.AtEndOfSheet && pdfSheet.CommentsAndNotesCollections.Count > 0)
            {
                var cnPageSettings = new PdfRenderSettings(pdfSheet.Worksheet.Workbook.RenderContext.FontEngine);
                cnPageSettings.CommentsAndNotes = CommentsAndNotes.None;
                cnPageSettings.ShowHeadings = false;
                cnPageSettings.ExportTime = pageSettings.ExportTime;
                pdfSheet.CommentsAndNotesSheet = PdfCommentsAndNotes.CreateCommentAndNotesPages(pdfSheet.CommentsAndNotesCollections, pdfSheet.Worksheet);
                // Register immediately, so the sheet is removed even if anything below or later in the build throws.
                _sheetsWithTemporaryComments.Add(pdfSheet);
                pdfSheet.CommentsAndNotes = new PdfRange(pdfSheet.CommentsAndNotesSheet.Dimension, false);
                pdfSheet.CommentsAndNotes = GetMaps(cnPageSettings, pdfSheet, pdfSheet.CommentsAndNotes);
            }
        }

        private void ReadDrawings(PdfWorksheet pdfSheet)
        {
            var worksheet = pdfSheet.Worksheet;
            if (worksheet?.Drawings == null) return;
            foreach (var drawing in worksheet.Drawings)
            {
                if (drawing is ExcelPicture picture)
                {
                    var image = picture.Image;
                    if (image?.ImageBytes != null && image.Type.HasValue)
                        pdfSheet.Drawings.Add(new PdfDrawing(picture));
                }
            }
        }
    }
}