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
using EPPlus.Export.Pdf.DocumentObjects;
using EPPlus.Export.Pdf.DocumentObjects.Functions;
using EPPlus.Export.Pdf.Enums;
using EPPlus.Export.Pdf.Layout;
using EPPlus.Export.Pdf.Resources;
using EPPlus.Export.Pdf.Settings;
using EPPlus.Graphics;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;

namespace EPPlus.Export.Pdf
{
    /// <summary>
    /// Class for exporting to PDF format.
    /// </summary>
    internal partial class ExcelPdf
    {
        private PdfDocumentSettings _documentSettings;
        private PdfDictionaries _dictionaries;
        internal List<PdfObject> _document = new List<PdfObject>();
        private readonly List<(PdfPage Page, PdfContentStream Content)> _taggedPages = new List<(PdfPage, PdfContentStream)>();
        private int _cmykIccObjectNumber;

        // Only created when Debug && PrintAsText; null otherwise, so no debug text is built in normal use.
        private StringBuilder _debugText;

        internal static string Header
        {
            get
            {
                return "%PDF-1.7\n";
            }
        }

        internal void SetDictionariesForTest(PdfDictionaries dictionaries)
        {
            _dictionaries = dictionaries;
        }

        internal void SetDocumentSettingsForTest(PdfDocumentSettings documentSettings)
        {
            _documentSettings = documentSettings;
        }

        //Get the label to use for pattern.
        private string GetPatternLabel(PdfCellLayout layout)
        {
            bool isPattern = (layout.CellFillData.PatternStyle != ExcelFillStyle.Solid && layout.CellFillData.PatternStyle != ExcelFillStyle.None) || layout.CellFillData.GradientFillData != null;
            if (isPattern)
            {
                var patternName = layout.CellFillData.id;
                if (patternName != null && _dictionaries.Patterns.ContainsKey(patternName))
                {
                    return _dictionaries.Patterns[patternName].Label;
                }
            }
            return null;
        }

        //Add Fonts //Need to update this method a bit. We should check for all default fonts and not only courier new? Also need to check if we are allowed to embedd the font.
        internal void AddFontData()
        {
            foreach (var f in _dictionaries.Fonts)
                Debug.WriteLine($"Fonts: {f.Key} → label={f.Value.Label} nr={f.Value.labelNumber}");
            if (_documentSettings.EmbeddFonts)
            {
                foreach (var font in _dictionaries.Fonts)
                {
                    var cidSet = font.Value.GetCidSet(_document.Count + 1);
                    if (cidSet != null) _document.Add(cidSet);
                    _document.Add(font.Value.GetEmbeddedFontStreamObject(_document.Count + 1));
                    _document.Add(font.Value.GetFontDescriptorObject(_document.Count + 1));
                    _document.Add(font.Value.GetCIDFontObject(_document.Count + 1));
                    _document.Add(font.Value.GetUnicodeCmapObject(_document.Count + 1));
                    _document.Add(font.Value.GetType0FontDictObject(_document.Count + 1));
                    font.Value.fontObjectNumber = font.Value.type0FontObjectNumber;
                }
            }
            else
            {
                foreach (var font in _dictionaries.Fonts)
                {
                    _document.Add(font.Value.GetFontDescriptorObject(_document.Count + 1));
                    _document.Add(font.Value.GetWidthsObject(_document.Count + 1));
                    _document.Add(font.Value.GetFontObject(_document.Count + 1));
                }
            }
        }

        //Add Patterns
        private void AddPatternData()
        {
            foreach (var pattern in _dictionaries.Patterns)
            {
                _document.Add(pattern.Value.GetPatternObject(_document.Count + 1));
            }
        }

        //Add Shadings and accompanying pattern
        private void AddShadingsData()
        {
            foreach (var shading in _dictionaries.Shadings)
            {
                var gradient = shading.Value.CellFillData.GradientFillData;
                if (gradient != null && gradient.GradientType == ExcelFillGradientType.Path)
                {
                    var boxFunction = new PdfPostScriptCalculatorFunction(_document.Count + 1, gradient);
                    _document.Add(boxFunction);
                    _document.Add(shading.Value.GetShadingObject(_document.Count + 1, boxFunction.objectNumber));
                }
                else
                {
                    _document.Add(shading.Value.GetShadingObject(_document.Count + 1));
                }
                _document.Add(shading.Value.GetShadingPatternObject(_document.Count + 1, _document.Count));
                int label = _dictionaries.Patterns.Last().Value.labelNumber + 1;
                var pr = new PdfPatternResource(label, shading.Value.CellFillData);
                pr.objectNumber = _document.Count;
                _dictionaries.Patterns.Add(shading.Value.CellFillData.id, pr);
            }
        }

        //Add Image Data
        private void AddImageData()
        {
            bool pdfA = _documentSettings.ArchiveFormat != PdfArchiveFormat.None;
            foreach (var image in _dictionaries.Images)
            {
                var img = image.Value.GetImageObject(_document.Count + 1, _documentSettings.BlackAndWhite, _documentSettings.CompressionLevel);
                if (img.HasSoftMask)
                {
                    var mask = PdfImageXObject.CreateSoftMask(_document.Count + 1, img.SoftMaskData, img.Width, img.Height);
                    _document.Add(mask);
                    img.SoftMaskObjectNumber = mask.objectNumber;
                    img.objectNumber = _document.Count + 1;
                    image.Value.objectNumber = img.objectNumber;
                }
                _document.Add(img);
                if (pdfA && img.IsDeviceCmyk)
                {
                    img.UseIccBasedColorSpace(EnsureCmykIccObjectNumber());
                }
            }
        }

        private int EnsureCmykIccObjectNumber()
        {
            if (_cmykIccObjectNumber == 0)
            {
                var icc = PdfIccProfileStream.CreateCmyk(_document.Count + 1);
                _document.Add(icc);
                _cmykIccObjectNumber = icc.objectNumber;
            }
            return _cmykIccObjectNumber;
        }

        //Create Page
        private PdfPage AddPage(int pagesObjectNumber, List<int> contentObjectNumbers, PdfRenderSettings settings)
        {
            var page = new PdfPage(_document.Count + 1, pagesObjectNumber, contentObjectNumbers, settings.PageSize, _dictionaries);
            _document.Add(page);
            return page;
        }

        //Create Pages
        private PdfPages AddPages()
        {
            var pages = new PdfPages(_document.Count + 1, new List<int> { });
            _document.Add(pages);
            return pages;
        }

        //Create Catalog
        private PdfCatalog AddCatalog(int pagesObjectNumber)
        {
            var catalog = new PdfCatalog(_document.Count + 1, pagesObjectNumber);
            _document.Add(catalog);
            return catalog;
        }

        //Create Content
        private void AddContent(PdfPageLayout pageLayout, PdfPage page, List<(PdfPageLayout Layout, int PageObj)> destIndex)
        {
            var pageSettings = pageLayout.Settings;
            double contentScale = pageSettings.ContentScale;
            double scaleAnchorX = pageSettings.ContentBounds.Left;
            double scaleAnchorY = pageSettings.ContentBounds.Top;
            var cells = pageLayout.ChildObjects.Where(t =>
                                                     (t is PdfCellLayout || t is PdfCellContentLayout || t is PdfCellBorderLayout || t is PdfDataBarLayout || t is PdfIconLayout) &&
                                                    !(t is PdfCellLayout cc && (cc.IsHeading || cc.IsPrintTitle)) &&
                                                    !(t is PdfCellContentLayout ccl && (ccl.IsHeaderFooter || ccl.IsHeading || ccl.IsPrintTitle || ccl.IsAddedContent)) &&
                                                    !(t is PdfCellBorderLayout cbl && cbl.IsPrintTitle)).ToList();
            var AdditionalContent = pageLayout.ChildObjects.OfType<PdfCellContentLayout>().Where(t => t.IsAddedContent && !(pageSettings.AdditionalContent != "null"));
            var headingLayouts = pageLayout.ChildObjects.Where(t => (t is PdfCellLayout cl && cl.IsHeading) || (t is PdfCellContentLayout ccl && ccl.IsHeading));
            var printTitleLayouts = pageLayout.ChildObjects.Where(t => (t is PdfCellLayout pl && pl.IsPrintTitle) || (t is PdfCellContentLayout pcl && pcl.IsPrintTitle) || (t is PdfCellBorderLayout pbl && pbl.IsPrintTitle));
            var contentStream = new PdfContentStream(_document.Count + 1);
            //Start page content clipping rectangle.
            contentStream.AddCommand("q");
            contentStream.AddContentScale(contentScale, scaleAnchorX, scaleAnchorY);
            contentStream.AddMarginClipping((PdfPageLayout)pageLayout, pageSettings);
            if (pageSettings.ShowGridLines)
            {
                contentStream.AddInnerGridLines(pageLayout);
            }
            foreach (PdfCellLayout fill in cells.OfType<PdfCellLayout>())
            {
                contentStream.AddCellLayout(fill, GetPatternLabel(fill));
            }
            foreach (PdfDataBarLayout bar in cells.OfType<PdfDataBarLayout>())
            {
                contentStream.AddDataBarLayout(bar);
            }
            foreach (PdfIconLayout icon in cells.OfType<PdfIconLayout>())
            {
                contentStream.AddIconLayout(icon);
            }
            foreach (PdfCellContentLayout content in cells.OfType<PdfCellContentLayout>())
            {
                contentStream.AddCellContentLayout(content, _dictionaries, pageSettings);
            }
            foreach (PdfCellBorderLayout border in cells.OfType<PdfCellBorderLayout>())
            {
                contentStream.AddBorderLayout(border);
            }
            foreach (PdfImageLayout image in pageLayout.ChildObjects.OfType<PdfImageLayout>())
            {
                if (image.IsHeaderFooter) continue;
                var imageResource = _dictionaries.AddImage(image.ImageBytes);
                contentStream.AddImage(imageResource.Label, image.LocalPosition.X, image.LocalPosition.Y, image.Size.X, image.Size.Y);
                if (PdfImageXObject.ProducesSoftMask(image.ImageBytes)) page.HasTransparency = true;
            }
            //Close the clipping rectangle.
            contentStream.AddCommand("Q");
            //Add headings
            contentStream.AddCommand("q");
            contentStream.AddContentScale(contentScale, scaleAnchorX, scaleAnchorY);
            foreach (var heading in headingLayouts)
            {
                switch (heading)
                {
                    case PdfCellLayout layout:
                        contentStream.AddCellLayout(layout, GetPatternLabel(layout)); break;
                    case PdfCellContentLayout contentLayout:
                        contentStream.AddCellContentLayout(contentLayout, _dictionaries, pageSettings); break;
                    case PdfCellBorderLayout borderLayout:
                        contentStream.AddBorderLayout(borderLayout); break;
                }
            }
            contentStream.AddCommand("Q");
            //Add outer gridlines
            if (pageSettings.ShowGridLines || pageSettings.ShowHeadings)
            {
                contentStream.AddCommand("q");
                contentStream.AddContentScale(contentScale, scaleAnchorX, scaleAnchorY);
                contentStream.AddOuterGridBorder(pageLayout);
                contentStream.AddPrintTitleGridLines(pageLayout);
                contentStream.AddCommand("Q");
            }
            //Add header and footer.
            foreach (var part in pageLayout.HeaderFooterParts)
            {
                bool scaleHf = pageLayout.ScaleHeaderFooterWithDocument;
                if (scaleHf)
                {
                    contentStream.AddCommand("q");
                    contentStream.AddContentScale(contentScale, part.ScalePivot.X, part.ScalePivot.Y);
                }

                foreach (var item in part.Items)
                {
                    switch (item)
                    {
                        case PdfCellContentLayout text:
                            contentStream.AddCellContentLayout(text, _dictionaries, pageSettings);
                            break;
                        case PdfImageLayout image:
                            var imageResource = _dictionaries.AddImage(image.ImageBytes);
                            contentStream.AddImage(imageResource.Label, image.LocalPosition.X, image.LocalPosition.Y, image.Size.X, image.Size.Y);
                            if (PdfImageXObject.ProducesSoftMask(image.ImageBytes)) page.HasTransparency = true;
                            break;
                    }
                }

                if (scaleHf)
                    contentStream.AddCommand("Q");
            }
            //Add print titles
            contentStream.AddCommand("q");
            contentStream.AddContentScale(contentScale, scaleAnchorX, scaleAnchorY);
            foreach (var titleCell in printTitleLayouts)
            {
                switch (titleCell)
                {
                    case PdfCellLayout layout:
                        contentStream.AddCellLayout(layout, GetPatternLabel(layout)); break;
                    case PdfCellContentLayout contentLayout:
                        contentStream.AddCellContentLayout(contentLayout, _dictionaries, pageSettings); break;
                    case PdfCellBorderLayout borderLayout:
                        contentStream.AddBorderLayout(borderLayout); break;
                }
            }
            contentStream.AddCommand("Q");
            foreach (var content in AdditionalContent)
            {
                contentStream.AddCellContentLayout(content, _dictionaries, pageSettings);
            }
            _document.Add(contentStream);
            page.contentObjectNumbers.Add(contentStream.objectNumber);
            if (_documentSettings.ArchiveFormat.IsLevelA())
            {
                _taggedPages.Add((page, contentStream));
            }
            foreach (var link in pageLayout.Links)
            {
                double lowerLeftX = contentScale * link.X + (1 - contentScale) * scaleAnchorX;
                double lowerLeftY = contentScale * link.Y + (1 - contentScale) * scaleAnchorY;
                double upperRightX = contentScale * (link.X + link.Width) + (1 - contentScale) * scaleAnchorX;
                double upperRightY = contentScale * (link.Y + link.Height) + (1 - contentScale) * scaleAnchorY;

                PdfLinkAnnotationObject annot;
                if (!string.IsNullOrEmpty(link.Uri))
                {
                    annot = new PdfLinkAnnotationObject(_document.Count + 1, lowerLeftX, lowerLeftY, upperRightX, upperRightY, link.Uri, link.ToolTip);
                }
                else if (link.TargetSheet != null && TryResolveDest(destIndex, link.TargetSheet, link.TargetRow, link.TargetColumn, out int destPageObj, out double destX, out double destY))
                {
                    annot = PdfLinkAnnotationObject.GoTo(_document.Count + 1, lowerLeftX, lowerLeftY, upperRightX, upperRightY, destPageObj, destX, destY, link.ToolTip);
                }
                else
                {
                    continue;
                }

                _document.Add(annot);
                page.annotationObjectNumbers.Add(annot.objectNumber);
            }
        }

        private void AddNamedDestinations(PdfCatalog catalog, List<(PdfPageLayout Layout, int PageObj)> destIndex, PdfCatalogLayout catLayout)
        {
            if (catLayout == null || catLayout.NamedDestinations.Count == 0) return;

            var namesObj = new PdfNamedDestinations(_document.Count + 1);
            var seenDest = new HashSet<string>(StringComparer.Ordinal);
            foreach (var nd in catLayout.NamedDestinations)
            {
                if (seenDest.Contains(nd.Name)) continue;
                if (TryResolveDest(destIndex, nd.Sheet, nd.Row, nd.Col, out int po, out double dx, out double dy))
                {
                    namesObj.Dests.Add((nd.Name, po, dx, dy));
                    seenDest.Add(nd.Name);
                }
            }
            if (namesObj.Dests.Count > 0)
            {
                _document.Add(namesObj);
                catalog.NamesObjectNumber = namesObj.objectNumber;
            }
        }

        private void AddOutline(PdfCatalog catalog, List<(PdfPageLayout Layout, int PageObj)> destIndex, PdfCatalogLayout catLayout)
        {
            var pageOrder = new Dictionary<int, int>();
            for (int i = 0; i < destIndex.Count; i++)
                pageOrder[destIndex[i].PageObj] = i;
            var sheets = new List<(string Name, int PageObj, double TopY, string BookmarkPrefix)>();
            var seenSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var commentsBySheet = new Dictionary<string, (int PageObj, double TopY)>(StringComparer.OrdinalIgnoreCase);
            foreach (var (L, obj) in destIndex)
            {
                if (!L.isCommentsPage && L.SheetName != null)
                {
                    if (seenSheets.Add(L.SheetName))
                        sheets.Add((L.SheetName, obj, L.Settings.PageSize.HeightPu, L.Settings.BookmarkNamePrefix));
                }
                else if (L.isCommentsPage && L.CommentsSourceSheet != null)
                {
                    if (!commentsBySheet.ContainsKey(L.CommentsSourceSheet))
                        commentsBySheet[L.CommentsSourceSheet] = (obj, L.Settings.PageSize.HeightPu);
                }
            }
            if (sheets.Count == 0) return;
            var outlines = new PdfOutlines(_document.Count + 1);
            _document.Add(outlines);
            var sheetItems = new List<PdfOutlineItem>();
            int totalVisible = 0;
            foreach (var sh in sheets)
            {
                var sheetItem = new PdfOutlineItem(_document.Count + 1)
                {
                    Title = sh.Name,
                    Parent = outlines.objectNumber,
                    DestPageObj = sh.PageObj,
                    DestX = 0d,
                    DestY = sh.TopY
                };
                _document.Add(sheetItem);
                sheetItems.Add(sheetItem);
                totalVisible++;
                var childItems = new List<PdfOutlineItem>();
                foreach (var k in BuildOutlineChildren(sh.Name, sh.BookmarkPrefix, catLayout, commentsBySheet, destIndex, pageOrder))
                {
                    var childItem = new PdfOutlineItem(_document.Count + 1)
                    {
                        Title = k.Title,
                        Parent = sheetItem.objectNumber,
                        DestPageObj = k.PageObj,
                        DestX = k.X,
                        DestY = k.Y
                    };
                    _document.Add(childItem);
                    childItems.Add(childItem);
                    totalVisible++;
                }
                if (childItems.Count > 0)
                {
                    for (int i = 0; i < childItems.Count; i++)
                    {
                        childItems[i].Prev = i > 0 ? childItems[i - 1].objectNumber : 0;
                        childItems[i].Next = i < childItems.Count - 1 ? childItems[i + 1].objectNumber : 0;
                    }
                    sheetItem.First = childItems[0].objectNumber;
                    sheetItem.Last = childItems[childItems.Count - 1].objectNumber;
                    sheetItem.Count = childItems.Count;
                }
            }
            for (int i = 0; i < sheetItems.Count; i++)
            {
                sheetItems[i].Prev = i > 0 ? sheetItems[i - 1].objectNumber : 0;
                sheetItems[i].Next = i < sheetItems.Count - 1 ? sheetItems[i + 1].objectNumber : 0;
            }
            outlines.First = sheetItems[0].objectNumber;
            outlines.Last = sheetItems[sheetItems.Count - 1].objectNumber;
            outlines.Count = totalVisible;
            catalog.OutlinesObjectNumber = outlines.objectNumber;
        }

        private static List<(string Title, int PageObj, double X, double Y)> BuildOutlineChildren(string sheetName, string prefix, PdfCatalogLayout catLayout, Dictionary<string, (int PageObj, double TopY)> commentsBySheet, List<(PdfPageLayout Layout, int PageObj)> destIndex, Dictionary<int, int> pageOrder)
        {
            bool hasPrefix = !string.IsNullOrEmpty(prefix);
            var kids = new List<(string Title, int PageObj, double X, double Y)>();
            if (catLayout != null)
            {
                foreach (var nd in catLayout.NamedDestinations)
                {
                    if (nd.Name == null) continue;
                    if (!string.Equals(nd.Sheet, sheetName, StringComparison.OrdinalIgnoreCase)) continue;
                    if (hasPrefix && !nd.Name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) continue;
                    string namePart = hasPrefix ? nd.Name.Substring(prefix.Length) : nd.Name;
                    string pretty = namePart.Replace('_', ' ').Trim();
                    string title = !string.IsNullOrWhiteSpace(nd.CellText) ? nd.CellText : pretty;
                    if (string.IsNullOrWhiteSpace(title)) continue;
                    if (!TryResolveDest(destIndex, nd.Sheet, nd.Row, nd.Col, out int po, out double dx, out double dy)) continue;
                    kids.Add((title, po, dx, dy));
                }
            }
            if (commentsBySheet.TryGetValue(sheetName, out var cm))
                kids.Add(("Comments & Notes", cm.PageObj, 0d, cm.TopY));

            kids.Sort((a, b) =>
            {
                int pa = pageOrder.TryGetValue(a.PageObj, out var va) ? va : int.MaxValue;
                int pb = pageOrder.TryGetValue(b.PageObj, out var vb) ? vb : int.MaxValue;
                if (pa != pb) return pa.CompareTo(pb);
                if (a.Y != b.Y) return b.Y.CompareTo(a.Y);
                return a.X.CompareTo(b.X);
            });
            return kids;
        }

        private static bool TryResolveDest(List<(PdfPageLayout Layout, int PageObj)> index, string sheet, int row, int col, out int pageObj, out double x, out double y)
        {
            pageObj = 0; x = 0; y = 0;
            foreach (var (L, obj) in index)
            {
                if (L.ColLeftX == null || L.SheetName == null) continue;
                if (!string.Equals(L.SheetName, sheet, StringComparison.OrdinalIgnoreCase)) continue;
                if (row < L.FromRow || row > L.ToRow || col < L.FromColumn || col > L.ToColumn) continue;

                double scale = L.Settings.ContentScale;
                x = scale * L.ColLeftX[col - L.FromColumn] + (1 - scale) * L.Settings.ContentBounds.Left;
                y = scale * L.RowTopY[row - L.FromRow] + (1 - scale) * L.Settings.ContentBounds.Top;
                pageObj = obj;
                return true;
            }
            return false;
        }

        private void AddFormFieldSuppressor(PdfCatalog catalog, PdfPage[] pageObjs)
        {
            if (!_documentSettings.SuppressFormFieldDetection) return;
            if (pageObjs.Length == 0) return;

            var page = pageObjs[0];
            var field = new PdfFormFieldObject(_document.Count + 1, page.objectNumber);
            _document.Add(field);
            page.annotationObjectNumbers.Add(field.objectNumber);   // widget must also be in the page's /Annots

            var acro = new PdfAcroForm(_document.Count + 1, new List<int> { field.objectNumber });
            _document.Add(acro);
            catalog.AcroFormObjectNumber = acro.objectNumber;
        }

        //Add Info
        private PdfInfoObject AddInfoObject(PdfDocumentInfo documentInfo)
        {
            var info = new PdfInfoObject(_document.Count + 1, documentInfo);
            _document.Add(info);
            return info;
        }

        //Add XMP metadata stream and link it from the catalog.
        private void AddMetadata(PdfCatalog catalog, PdfDocumentInfo docInfo)
        {
            GetPdfAIdentification(_documentSettings.ArchiveFormat, out int part, out string conformance);
            var metadata = new PdfMetadata(_document.Count + 1, docInfo, part, conformance);
            _document.Add(metadata);
            catalog.MetadataObjectNumber = metadata.objectNumber;
        }

        // Maps the archival format to its PDF/A identification (pdfaid:part / pdfaid:conformance).
        private static void GetPdfAIdentification(PdfArchiveFormat format, out int part, out string conformance)
        {
            switch (format)
            {
                case PdfArchiveFormat.PdfA2a: part = 2; conformance = "A"; break;
                case PdfArchiveFormat.PdfA3a: part = 3; conformance = "A"; break;
                case PdfArchiveFormat.PdfA2b: part = 2; conformance = "B"; break;
                case PdfArchiveFormat.PdfA3b: part = 3; conformance = "B"; break;
                case PdfArchiveFormat.PdfA2u: part = 2; conformance = "U"; break;
                case PdfArchiveFormat.PdfA3u: part = 3; conformance = "U"; break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(format), format, "Unsupported archival PDF format.");
            }
        }

        //Add the sRGB output intent and its embedded ICC profile.
        private void AddOutputIntent(PdfCatalog catalog)
        {
            var profile = PdfIccProfileStream.CreateSRgb(_document.Count + 1);
            _document.Add(profile);
            var intent = new PdfOutputIntent(_document.Count + 1, profile.objectNumber, PdfIccProfileStream.SRgbOutputConditionIdentifier);
            _document.Add(intent);
            catalog.OutputIntentObjectNumber = intent.objectNumber;
        }

        // Builds the logical structure tree (PDF/A level A) from the tagged content collected per page.
        private void AddStructureTree(PdfCatalog catalog)
        {
            // Tree root first, so children can reference it as their parent.
            var treeRoot = new PdfStructTreeRoot(_document.Count + 1);
            _document.Add(treeRoot);

            // One Document element: the tree root's only child and the parent of every tagged leaf.
            var docElem = new PdfStructElem(_document.Count + 1, "Document", treeRoot.objectNumber) { Kids = new List<int>() };
            _document.Add(docElem);

            var pageEntries = new List<KeyValuePair<int, List<int>>>();
            int structParents = 0;
            foreach (var (page, content) in _taggedPages)
            {
                var leavesByMcid = new List<int>();
                foreach (var tagged in content.TaggedContent)
                {
                    var leaf = new PdfStructElem(_document.Count + 1, tagged.StructType, docElem.objectNumber)
                    {
                        PageObjectNumber = page.objectNumber,
                        Mcid = tagged.Mcid
                    };
                    _document.Add(leaf);
                    docElem.Kids.Add(leaf.objectNumber);
                    leavesByMcid.Add(leaf.objectNumber);
                }
                page.StructParentsIndex = structParents;
                pageEntries.Add(new KeyValuePair<int, List<int>>(structParents, leavesByMcid));
                structParents++;
            }

            var parentTree = new PdfStructParentTree(_document.Count + 1);
            parentTree.Entries.AddRange(pageEntries);
            _document.Add(parentTree);

            treeRoot.RootElemObjectNumber = docElem.objectNumber;
            treeRoot.ParentTreeObjectNumber = parentTree.objectNumber;
            treeRoot.ParentTreeNextKey = structParents;

            catalog.StructTreeRootObjectNumber = treeRoot.objectNumber;
            if (!string.IsNullOrEmpty(_documentSettings.Language))
            {
                catalog.Lang = _documentSettings.Language;
            }
            else if (_documentSettings.ArchiveFormat.IsLevelA())
            {
                catalog.Lang = "en-US";
            }
        }

        //Creates the Pdf document and writes it to a file.
        internal void CreatePdf(PdfDocumentSettings documentSettings, PdfDictionaries dictionaries, Transform layout, string fileName)
        {
            // Opened outside the try, so a file we never opened (e.g. locked by another process) is never deleted.
            var fs = new FileStream(fileName, FileMode.Create, FileAccess.Write, FileShare.None);
            try
            {
                using (fs)
                {
                    CreatePdf(documentSettings, dictionaries, layout, fs);
                }
            }
            catch
            {
                // Don't leave a truncated PDF behind.
                TryDeleteFile(fileName);
                throw;
            }
            WriteDebugText(fileName);
        }

        //Creates the Pdf document and writes it to a stream.
        internal void CreatePdf(PdfDocumentSettings documentSettings, PdfDictionaries dictionaries, Transform layout, Stream stream)
        {
            ValidateStream(stream);
            PdfCatalog catalog;
            PdfInfoObject info;

            var sw = System.Diagnostics.Stopwatch.StartNew();

            BuildDocument(documentSettings, dictionaries, layout, out catalog, out info);
            
            
            System.Diagnostics.Debug.WriteLine($"BuildDocument: {sw.ElapsedMilliseconds} ms");
            sw.Restart();


            // Each object is serialized to a reusable buffer and then copied to the target stream.
            // Cross-reference offsets are counted from the bytes written, so the target stream
            // does not need to be seekable.
            var crossRefTable = new PdfCrossRefTable();
            long offset = 0;
            using (var buffer = new MemoryStream())
            using (var bw = new BinaryWriter(buffer, Encoding.ASCII))
            {
                var writer = new PdfWriter(bw, _debugText != null, _documentSettings.CompressionLevel);
                WriteHeader(writer);
                offset += FlushBuffer(bw, buffer, stream);

                foreach (var pdfObj in _document)
                {
                    crossRefTable.AddPosition(offset);
                    WriteObject(writer, pdfObj);
                    offset += FlushBuffer(bw, buffer, stream);
                }

                WriteCrossRefAndTrailer(writer, crossRefTable, offset, catalog, info);
                FlushBuffer(bw, buffer, stream);
                _debugText?.Append(writer.DebugText);
            }
            stream.Flush();

            System.Diagnostics.Debug.WriteLine($"Write: {sw.ElapsedMilliseconds} ms");
        }

        // Phase 1: builds all PDF objects in memory. Pure CPU work, shared by the sync and async paths.
        private void BuildDocument(PdfDocumentSettings documentSettings, PdfDictionaries dictionaries, Transform layout, out PdfCatalog catalog, out PdfInfoObject info)
        {
            _documentSettings = documentSettings;
            _dictionaries = dictionaries;
            _debugText = documentSettings.Debug && documentSettings.PrintAsText ? new StringBuilder() : null;
            catalog = AddCatalog(2);
            //Create Pages
            var pages = AddPages();
            //Create Fonts
            AddFontData();
            //Create Patterns
            AddPatternData();
            //Create Shadings
            AddShadingsData();
            //Create Page and Content
            var pageObjs = new PdfPage[layout.ChildObjects.Count];
            var destIndex = new List<(PdfPageLayout Layout, int PageObj)>();
            for (int i = 0; i < layout.ChildObjects.Count; i++)
            {
                var pageLayout = (PdfPageLayout)layout.ChildObjects[i];
                pageObjs[i] = AddPage(2, new List<int>(), pageLayout.Settings);
                destIndex.Add((pageLayout, pageObjs[i].objectNumber));
                pages.pageObjectNumbers.Add(pageObjs[i].objectNumber);
            }
            for (int i = 0; i < layout.ChildObjects.Count; i++)
            {
                AddContent((PdfPageLayout)layout.ChildObjects[i], pageObjs[i], destIndex);
            }
            AddFormFieldSuppressor(catalog, pageObjs);
            var catLayout = layout as PdfCatalogLayout;
            //Create Named destinations
            AddNamedDestinations(catalog, destIndex, catLayout);
            //Create Bookmark outlines
            AddOutline(catalog, destIndex, catLayout);
            //Create Image data
            AddImageData();
            var docInfo = PdfDocumentInfo.From(_documentSettings);
            info = AddInfoObject(docInfo);
            if (_documentSettings.ArchiveFormat != PdfArchiveFormat.None)
            {
                AddMetadata(catalog, docInfo);
                AddOutputIntent(catalog);
                if (_documentSettings.ArchiveFormat.IsLevelA())
                    AddStructureTree(catalog);
            }
        }

        private static void ValidateStream(Stream stream)
        {
            if (stream == null) throw new ArgumentNullException(nameof(stream));
            if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        }

        private void WriteHeader(PdfWriter w)
        {
            w.Text(Header);
            if (_documentSettings.ArchiveFormat != PdfArchiveFormat.None)
            {
                // PDF/A: a binary marker comment (four bytes > 127) so every tool treats the file
                // as binary. Written as raw bytes because PdfWriter.Text emits ASCII, which would
                // otherwise turn the high bytes into '?'.
                w.Text("%");
                w.Bytes(new byte[] { 0xE2, 0xE3, 0xCF, 0xD3 });
                w.Text("\n");
            }
        }

        private void WriteObject(PdfWriter w, PdfObject pdfObj)
        {
            pdfObj.Write(w);
        }

        private static string CreateFileId()
        {
            var bytes = Guid.NewGuid().ToByteArray();
            var sb = new StringBuilder(bytes.Length * 2);
            foreach (var b in bytes)
            {
                sb.Append(b.ToString("X2"));
            }
            return sb.ToString();
        }

        private void WriteCrossRefAndTrailer(PdfWriter w, PdfCrossRefTable crossRefTable, long offset, PdfCatalog catalog, PdfInfoObject info)
        {
            crossRefTable.Write(w, offset, _document.Count);
            string fileId = _documentSettings.ArchiveFormat != PdfArchiveFormat.None ? CreateFileId() : null;
            PdfTrailer.Write(w, _document.Count, catalog.objectNumber, info.objectNumber, crossRefTable.StartPosition, fileId);
        }

        // Copies the buffered bytes to the target, resets the buffer and returns the number of bytes written.
        private static long FlushBuffer(BinaryWriter bw, MemoryStream buffer, Stream target)
        {
            bw.Flush();
            long length = buffer.Length;
            target.Write(buffer.GetBuffer(), 0, (int)length);
            buffer.Position = 0;
            buffer.SetLength(0);
            return length;
        }

        //Write pdf as txt for debug.
        private void WriteDebugText(string fileName)
        {
            if (_debugText == null) return;
            using (var fs = new FileStream(fileName + ".txt", FileMode.Create, FileAccess.Write))
            using (var wr = new StreamWriter(fs))
            {
                wr.Write(_debugText.ToString());
            }
        }

        private static void TryDeleteFile(string fileName)
        {
            try
            {
                File.Delete(fileName);
            }
            catch (IOException)
            {
            }
            catch (UnauthorizedAccessException)
            {
            }
        }
    }
}