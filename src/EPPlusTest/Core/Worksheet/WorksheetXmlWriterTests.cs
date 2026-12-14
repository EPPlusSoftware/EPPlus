/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  10/12/2026         EPPlus Software AB       Initial release, tests for issue #2572
  12/02/2026         EPPlus Software AB       Tests for element lookup (GetBlock) and extLst handling (ExtLstHelper)
 *************************************************************************************************/
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.ConditionalFormatting;
using OfficeOpenXml.Core.Worksheet.XmlWriter;
using OfficeOpenXml.ExcelXMLWriter;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml;

namespace EPPlusTest.Core.Worksheet
{
    /// <summary>
    /// Tests for the XML written by the worksheet XML writer.
    /// The prefix tests use a worksheet where the main schema has a namespace prefix (x:) and no default namespace,
    /// as written by the Open XML SDK. Any element written without the prefix ends up in no namespace.
    /// </summary>
    [TestClass]
    public class WorksheetXmlWriterTests : TestBase
    {
        private const string PrefixedWorkbook = "sc1083-sdk.xlsx";
        private const string CalcFlagsWorkbook = "sc1083-flags.xlsx";
        private const string WorksheetPart = "xl/worksheets/sheet1.xml";
        private const string SchemaMainX14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

        /// <summary>
        /// Issue #2572: Shared formula children were written as &lt;f&gt; without the namespace prefix,
        /// so Excel treated the cells as constants.
        /// </summary>
        [TestMethod]
        public void SharedFormulaChildKeepsNamespacePrefix()
        {
            const string outputName = "WorksheetXmlWriter_SharedFormulaChild.xlsx";
            using (var p = OpenTemplatePackage(PrefixedWorkbook))
            {
                SaveWorkbook(outputName, p);
            }

            var doc = LoadPartXml(outputName, WorksheetPart);
            var nsm = CreateNamespaceManager(doc);

            //Guard: the shared formula children must be written, otherwise the test does not exercise the shared formula path.
            Assert.IsNotNull(doc.SelectSingleNode("//m:c[@r='C4']/m:f[@t='shared']", nsm), "C4 has no shared formula in the main namespace.");
            Assert.IsNotNull(doc.SelectSingleNode("//m:c[@r='C5']/m:f[@t='shared']", nsm), "C5 has no shared formula in the main namespace.");
            AssertNoElementsWithoutNamespace(doc);
        }

        /// <summary>
        /// Issue #2572: Icon set cfvo elements were written without the namespace prefix,
        /// so Excel reported the workbook as corrupt.
        /// </summary>
        [TestMethod]
        public void IconSetCfvoKeepsNamespacePrefix()
        {
            const string outputName = "WorksheetXmlWriter_IconSetCfvo.xlsx";
            using (var p = OpenTemplatePackage(PrefixedWorkbook))
            {
                var ws = p.Workbook.Worksheets[0];
                ws.ConditionalFormatting.AddThreeIconSet(ws.Cells["A2:A5"], eExcelconditionalFormatting3IconsSetType.Arrows);
                SaveWorkbook(outputName, p);
            }

            var doc = LoadPartXml(outputName, WorksheetPart);

            //Guard: the icon set must be written, otherwise the test does not exercise the cfvo path.
            Assert.IsTrue(doc.GetElementsByTagName("iconSet", ExcelPackage.schemaMain).Count > 0, "No iconSet element was written.");
            AssertNoElementsWithoutNamespace(doc);
        }

        /// <summary>
        /// Issue #2572: The children of x14:dxf in extLst conditional formatting were written without the main namespace prefix,
        /// so Excel silently dropped the format of the rule.
        /// </summary>
        [TestMethod]
        public void ExtLstDxfChildrenKeepNamespacePrefix()
        {
            const string outputName = "WorksheetXmlWriter_ExtLstDxf.xlsx";
            using (var p = OpenTemplatePackage(PrefixedWorkbook))
            {
                var ws = p.Workbook.Worksheets[0];
                var ws2 = p.Workbook.Worksheets.Add("Sheet2");
                ws2.Cells["A1"].Value = 3;

                //A reference to another worksheet forces the rule into extLst (x14).
                var cf = ws.ConditionalFormatting.AddExpression(ws.Cells["A2:A5"]);
                cf.Formula = "A2>Sheet2!$A$1";
                cf.Style.Font.Bold = true;
                cf.Style.Fill.BackgroundColor.Color = System.Drawing.Color.Yellow;
                SaveWorkbook(outputName, p);
            }

            var doc = LoadPartXml(outputName, WorksheetPart);

            //Guard: the rule must be written to extLst, otherwise the test does not exercise the dxf path.
            Assert.IsTrue(doc.GetElementsByTagName("conditionalFormatting", SchemaMainX14).Count > 0, "The rule was not written to extLst.");
            Assert.IsTrue(doc.GetElementsByTagName("dxf", SchemaMainX14).Count > 0, "No x14:dxf element was written.");
            AssertNoElementsWithoutNamespace(doc);
        }

        /// <summary>
        /// Issue #2572: The aca and ca attributes of an array formula leaked to the following formula cells,
        /// as the attribute string was only reset for cells with flags.
        /// </summary>
        [TestMethod]
        public void CalcAttributesDoNotLeakToNextFormulaCell()
        {
            const string outputName = "WorksheetXmlWriter_CalcAttributes.xlsx";
            using (var p = OpenTemplatePackage(CalcFlagsWorkbook))
            {
                SaveWorkbook(outputName, p);
            }

            var doc = LoadPartXml(outputName, WorksheetPart);
            var nsm = CreateNamespaceManager(doc);

            //Guard: the array formula must keep its calc attributes, otherwise there is nothing that can leak.
            var arrayFormula = doc.SelectSingleNode("//m:c[@r='D2']/m:f", nsm) as XmlElement;
            Assert.IsNotNull(arrayFormula, "D2 has no formula element.");
            Assert.AreEqual("1", arrayFormula.GetAttribute("aca"), "D2 lost its aca attribute on load or save.");

            foreach (var address in new[] { "C3", "C4", "C5" })
            {
                var formula = doc.SelectSingleNode($"//m:c[@r='{address}']/m:f", nsm) as XmlElement;
                Assert.IsNotNull(formula, $"{address} has no formula element.");
                Assert.IsFalse(formula.HasAttribute("aca"), $"{address} inherited aca from a previous cell.");
                Assert.IsFalse(formula.HasAttribute("ca"), $"{address} inherited ca from a previous cell.");
            }
        }

        #region Element lookup (GetBlock) and extLst (ExtLstHelper)
        private const string TestExtNamespace = "urn:epplus:test";
        private const string SheetTestExtUri = "{6A2A86CE-8B1F-4B7B-9C49-5D3E2F0A1B01}";
        private const string ViewTestExtUri = "{6A2A86CE-8B1F-4B7B-9C49-5D3E2F0A1B02}";
        private const string SparklineExtUri = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";
        private const string ConditionalFormattingExtUri = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";

        /// <summary>
        /// The element lookup matched the tag name anywhere inside a tag, so a code name containing "cols"
        /// was taken as the cols placeholder. The sheetPr element was lost, or the start of the document was written twice.
        /// </summary>
        [TestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public void CodeNameContainingElementNameDoesNotCorruptWorksheet(bool withTabColor)
        {
            var outputName = $"WorksheetXmlWriter_CodeName_{(withTabColor ? "TabColor" : "NoTabColor")}.xlsx";
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.CodeModuleName = "Protocols";
                if (withTabColor)
                {
                    ws.TabColor = System.Drawing.Color.Red;
                }
                ws.Column(1).Width = 20;
                ws.Cells["A1"].Value = 1;
                SaveWorkbook(outputName, p);
            }

            var doc = LoadPartXml(outputName, WorksheetPart);
            var nsm = CreateNamespaceManager(doc);

            var sheetPr = doc.SelectSingleNode("/m:worksheet/m:sheetPr", nsm) as XmlElement;
            Assert.IsNotNull(sheetPr, "sheetPr was lost.");
            Assert.AreEqual("Protocols", sheetPr.GetAttribute("codeName"));
            Assert.AreEqual(withTabColor ? 1 : 0, doc.SelectNodes("/m:worksheet/m:sheetPr/m:tabColor", nsm).Count);
            Assert.AreEqual(1, doc.SelectNodes("/m:worksheet/m:cols", nsm).Count, "There must be exactly one cols element.");
            Assert.AreEqual(1, doc.SelectNodes("/m:worksheet/m:cols/m:col", nsm).Count, "The column was not written.");
            AssertChildOrder(doc, "sheetPr", "sheetFormatPr", "cols", "sheetData");

            using (var p = new ExcelPackage(new FileInfo(_worksheetPath + outputName)))
            {
                var ws = p.Workbook.Worksheets[0];
                Assert.AreEqual(1D, ws.Cells["A1"].GetValue<double>());
                Assert.AreEqual(20D, ws.Column(1).Width, 0.001);
            }
        }

        /// <summary>
        /// The extLst was located from the start of the document, so the extLst of a sheetView was used instead of the worksheet's.
        /// The worksheet's own ext elements were dropped and the sheetView's ext was copied to the worksheet.
        /// </summary>
        [TestMethod]
        public void NestedExtLstDoesNotReplaceWorksheetExtLst()
        {
            const string firstName = "WorksheetXmlWriter_NestedExtLst_1.xlsx";
            const string outputName = "WorksheetXmlWriter_NestedExtLst_2.xlsx";
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var ws2 = p.Workbook.Worksheets.Add("Sheet2");
                ws2.Cells["A1"].Value = 3;
                for (var r = 1; r <= 5; r++)
                {
                    ws.Cells[r, 1].Value = r;
                }

                var sheetView = ws.WorksheetXml.SelectSingleNode("//*[local-name()='sheetView']") as XmlElement;
                Assert.IsNotNull(sheetView, "The new worksheet has no sheetView.");
                AddTestExt(sheetView, ViewTestExtUri, "view");
                AddTestExt(ws.WorksheetXml.DocumentElement, SheetTestExtUri, "sheet");
                AddCrossSheetConditionalFormatting(ws);
                SaveWorkbook(firstName, p);
            }

            AssertNestedExtLst(LoadPartXml(firstName, WorksheetPart), firstName);

            //Load and save again, so the ext elements also pass the load path.
            using (var p = new ExcelPackage(new FileInfo(_worksheetPath + firstName)))
            {
                SaveWorkbook(outputName, p);
            }

            AssertNestedExtLst(LoadPartXml(outputName, WorksheetPart), outputName);
        }

        /// <summary>
        /// ExtLstHelper assumed an unprefixed extLst ("&lt;ExtLst&gt;".Length) and split on "&lt;/ext&gt;",
        /// so a worksheet with a prefixed main namespace and a kept ext element was written as invalid xml.
        /// </summary>
        [TestMethod]
        public void PrefixedExtLstWithKeptExtIsWellFormed()
        {
            const string firstName = "WorksheetXmlWriter_PrefixedExtLst_1.xlsx";
            const string outputName = "WorksheetXmlWriter_PrefixedExtLst_2.xlsx";
            using (var p = OpenTemplatePackage(PrefixedWorkbook))
            {
                var ws = p.Workbook.Worksheets[0];
                Assert.IsFalse(string.IsNullOrEmpty(ws.WorksheetXml.DocumentElement.Prefix), "The template worksheet must use a prefix for the main namespace.");
                var ws2 = p.Workbook.Worksheets.Add("Sheet2");
                ws2.Cells["A1"].Value = 3;

                AddTestExt(ws.WorksheetXml.DocumentElement, SheetTestExtUri, "sheet");
                AddCrossSheetConditionalFormatting(ws);
                SaveWorkbook(firstName, p);
            }

            AssertPrefixedExtLst(LoadPartXml(firstName, WorksheetPart));

            //Load and save again, so the kept ext element goes through ExtLstHelper as read from the file.
            using (var p = new ExcelPackage(new FileInfo(_worksheetPath + firstName)))
            {
                SaveWorkbook(outputName, p);
            }

            AssertPrefixedExtLst(LoadPartXml(outputName, WorksheetPart));
        }

        [TestMethod]
        public void GetBlockMatchesElementNameOnly()
        {
            var xml = $"<worksheet xmlns=\"{ExcelPackage.schemaMain}\"><sheetPr codeName=\"a>cols\"/><!-- <cols/> --><sheetFormatPr defaultRowHeight=\"15\"/><cols/><sheetData/></worksheet>";
            int start = 0, end = 0;
            GetBlock.Pos(xml, "cols", ref start, ref end);
            Assert.AreEqual("<cols/>", xml.Substring(start, end - start));

            start = 0; end = 0;
            GetBlock.Pos(xml, "mergeCells", ref start, ref end);
            Assert.AreEqual(-1, start);
            Assert.AreEqual(-1, end);
        }

        [TestMethod]
        public void GetBlockMatchesPrefixedElementsAndSkipsNestedElements()
        {
            var nested = "<x:extLst><x:ext uri=\"{A}\"><y/></x:ext></x:extLst>";
            var sheetExtLst = "<x:extLst><x:ext uri=\"{B}\"><z><x:extLst><x:ext uri=\"{C}\"/></x:extLst></z></x:ext></x:extLst>";
            var xml = $"<x:worksheet xmlns:x=\"{ExcelPackage.schemaMain}\"><x:sheetViews><x:sheetView workbookViewId=\"0\">{nested}</x:sheetView></x:sheetViews><x:sheetData/>{sheetExtLst}</x:worksheet>";
            int start = 0, end = 0;
            GetBlock.Pos(xml, "extLst", ref start, ref end);
            Assert.AreEqual(sheetExtLst, xml.Substring(start, end - start));
        }

        [TestMethod]
        public void GetBlockThrowsWhenEndTagIsMissing()
        {
            int start = 0, end = 0;
            Assert.ThrowsExactly<InvalidDataException>(() => GetBlock.Pos("<worksheet><cols><col/></worksheet>", "cols", ref start, ref end));
        }

        [TestMethod]
        public void ExtLstHelperKeepsPrefixedExtElements()
        {
            var sparklineExt = $"<x:ext xmlns:x14=\"{SchemaMainX14}\" uri=\"{SparklineExtUri}\"><x14:sparklineGroups/></x:ext>";
            var xml = $"<x:worksheet xmlns:x=\"{ExcelPackage.schemaMain}\"><x:sheetData/><x:extLst>{sparklineExt}</x:extLst></x:worksheet>";
            int start = 0, end = 0;
            GetBlock.Pos(xml, "extLst", ref start, ref end);

            var helper = new ExtLstHelper(xml, start, end);
            var cfExt = $"<x:ext xmlns:x14=\"{SchemaMainX14}\" uri=\"{ConditionalFormattingExtUri}\"><x14:conditionalFormattings/></x:ext>";
            helper.InsertExt(ConditionalFormattingExtUri, cfExt, "");

            Assert.AreEqual(2, helper.extCount);
            Assert.AreEqual($"<x:extLst>{cfExt}{sparklineExt}</x:extLst>", helper.GetWholeExtLst("x:"));
        }

        [TestMethod]
        public void ExtLstHelperInsertsAfterUriAndReplacesSameUri()
        {
            var xml = $"<worksheet xmlns=\"{ExcelPackage.schemaMain}\"><extLst><ext uri=\"{{A}}\"><a/></ext><ext uri=\"{{B}}\"><b/></ext></extLst></worksheet>";
            int start = 0, end = 0;
            GetBlock.Pos(xml, "extLst", ref start, ref end);

            var helper = new ExtLstHelper(xml, start, end);
            helper.InsertExt("{C}", "<ext uri=\"{C}\"><c/></ext>", "{A}");
            helper.InsertExt("{B}", "<ext uri=\"{B}\"><b2/></ext>", "");
            helper.InsertExt("{D}", "<ext uri=\"{D}\"><d/></ext>", "{Missing}");
            helper.InsertExt("{E}", "", "");

            Assert.AreEqual("<extLst><ext uri=\"{A}\"><a/></ext><ext uri=\"{C}\"><c/></ext><ext uri=\"{B}\"><b2/></ext><ext uri=\"{D}\"><d/></ext></extLst>", helper.GetWholeExtLst(""));
        }

        private static void AddTestExt(XmlElement parent, string uri, string value)
        {
            var doc = parent.OwnerDocument;
            XmlElement extLst = null;
            foreach (XmlNode child in parent.ChildNodes)
            {
                if (child is XmlElement e && e.LocalName == "extLst" && e.NamespaceURI == ExcelPackage.schemaMain)
                {
                    extLst = e;
                }
            }
            if (extLst == null)
            {
                extLst = doc.CreateElement(parent.Prefix, "extLst", ExcelPackage.schemaMain);
                parent.AppendChild(extLst);
            }

            var ext = doc.CreateElement(parent.Prefix, "ext", ExcelPackage.schemaMain);
            ext.SetAttribute("uri", uri);
            var valueElement = doc.CreateElement("t", "value", TestExtNamespace);
            valueElement.InnerText = value;
            ext.AppendChild(valueElement);
            extLst.AppendChild(ext);
        }

        private static void AddCrossSheetConditionalFormatting(ExcelWorksheet ws)
        {
            //A reference to another worksheet forces the rule into extLst (x14), so ExtLstHelper inserts an ext element.
            var cf = ws.ConditionalFormatting.AddExpression(ws.Cells["A1:A5"]);
            cf.Formula = "A1>Sheet2!$A$1";
            cf.Style.Font.Bold = true;
        }

        private static XmlNamespaceManager CreateExtNamespaceManager(XmlDocument doc)
        {
            var nsm = CreateNamespaceManager(doc);
            nsm.AddNamespace("x14", SchemaMainX14);
            nsm.AddNamespace("t", TestExtNamespace);
            return nsm;
        }

        private static void AssertNestedExtLst(XmlDocument doc, string fileName)
        {
            var nsm = CreateExtNamespaceManager(doc);
            Assert.AreEqual(1, doc.SelectNodes("/m:worksheet/m:extLst", nsm).Count, $"{fileName}: The worksheet must have one extLst.");
            Assert.AreEqual(1, doc.SelectNodes($"/m:worksheet/m:extLst/m:ext[@uri='{SheetTestExtUri}']/t:value", nsm).Count, $"{fileName}: The worksheet's own ext was lost.");
            Assert.AreEqual(0, doc.SelectNodes($"/m:worksheet/m:extLst/m:ext[@uri='{ViewTestExtUri}']", nsm).Count, $"{fileName}: The sheetView's ext was copied to the worksheet.");
            Assert.AreEqual(1, doc.SelectNodes($"//m:sheetView/m:extLst/m:ext[@uri='{ViewTestExtUri}']/t:value", nsm).Count, $"{fileName}: The sheetView's ext was lost.");
            Assert.AreEqual(1, doc.SelectNodes("/m:worksheet/m:extLst/m:ext/x14:conditionalFormattings", nsm).Count, $"{fileName}: The conditional formatting ext was not written once.");
        }

        private static void AssertPrefixedExtLst(XmlDocument doc)
        {
            var nsm = CreateExtNamespaceManager(doc);
            Assert.AreEqual(1, doc.SelectNodes("/m:worksheet/m:extLst", nsm).Count, "The worksheet must have one extLst.");
            Assert.AreEqual(1, doc.SelectNodes($"/m:worksheet/m:extLst/m:ext[@uri='{SheetTestExtUri}']/t:value", nsm).Count, "The kept ext was lost or duplicated.");
            Assert.AreEqual(1, doc.SelectNodes("/m:worksheet/m:extLst/m:ext/x14:conditionalFormattings", nsm).Count, "The conditional formatting ext was not written once.");
            AssertNoElementsWithoutNamespace(doc);
        }

        private static void AssertChildOrder(XmlDocument doc, params string[] localNames)
        {
            var children = doc.DocumentElement.ChildNodes.OfType<XmlElement>().Select(e => e.LocalName).ToList();
            var previous = -1;
            foreach (var name in localNames)
            {
                var ix = children.IndexOf(name);
                Assert.IsTrue(ix > previous, $"{name} is missing or out of order. Children: {string.Join(", ", children)}");
                previous = ix;
            }
        }
        #endregion

        private static XmlNamespaceManager CreateNamespaceManager(XmlDocument doc)
        {
            var nsm = new XmlNamespaceManager(doc.NameTable);
            nsm.AddNamespace("m", ExcelPackage.schemaMain);
            return nsm;
        }

        private static XmlDocument LoadPartXml(string fileName, string partName)
        {
            using (var fileStream = File.OpenRead(_worksheetPath + fileName))
            using (var zipStream = new OfficeOpenXml.Packaging.Ionic.Zip.ZipInputStream(fileStream))
            {
                OfficeOpenXml.Packaging.Ionic.Zip.ZipEntry entry;
                while ((entry = zipStream.GetNextEntry()) != null)
                {
                    if (entry.FileName.Equals(partName, StringComparison.OrdinalIgnoreCase))
                    {
                        var doc = new XmlDocument();
                        doc.Load(zipStream);
                        return doc;
                    }
                }
            }
            Assert.Fail($"Part {partName} is missing in {fileName}");
            return null;
        }

        private static void AssertNoElementsWithoutNamespace(XmlDocument doc)
        {
            var offenders = new List<string>();
            foreach (XmlElement element in doc.GetElementsByTagName("*"))
            {
                if (string.IsNullOrEmpty(element.NamespaceURI))
                {
                    var xml = element.OuterXml;
                    offenders.Add(xml.Length > 120 ? xml.Substring(0, 120) : xml);
                }
            }
            Assert.AreEqual(0, offenders.Count, "Elements without namespace: " + string.Join(" | ", offenders));
        }
    }
}