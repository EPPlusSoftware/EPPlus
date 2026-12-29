using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System.IO;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// Excel stores the range of the auto filter in the hidden name _xlnm._FilterDatabase as well. The two must match.
    /// </summary>
    [TestClass]
    public class FilterDatabaseNameTests
    {
        private const string FilterName = "_xlnm._FilterDatabase";

        [TestMethod]
        public void NameIsExtendedInLoadedWorkbook()
        {
            using (var ms = new MemoryStream())
            {
                using (var p = new ExcelPackage())
                {
                    p.Workbook.Worksheets.Add("It's").Cells["A1:C5"].AutoFilter = true;
                    p.SaveAs(ms);
                }
                using (var p = new ExcelPackage(ms))
                {
                    var ws = p.Workbook.Worksheets["It's"];

                    ws.InsertRow(6, 2, 5, eRowCopySettings.AutoFilter);

                    Assert.AreEqual("A1:C7", ws.AutoFilter.Address.Address);
                    Assert.AreEqual("'It''s'!$A$1:$C$7", ws.Names[FilterName].FullAddress);
                    Assert.IsTrue(ws.Names[FilterName].IsNameHidden);
                    Assert.AreEqual(1, ws.Names.Count);

                    p.Save();
                    var xml = p.Workbook.WorkbookXml.GetElementsByTagName("definedName")[0];
                    Assert.AreEqual("'It''s'!$A$1:$C$7", xml.InnerText);
                }
            }
        }

        [TestMethod]
        public void FormulasInTheFilterAreKept()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["B2:B5"].Formula = "A2*2";
                ws.Cells["A1:C5"].AutoFilter = true;

                ws.InsertRow(6, 1, 5, eRowCopySettings.AutoFilter | eRowCopySettings.Formulas);

                Assert.AreEqual("A2*2", ws.Cells["B2"].Formula);
                Assert.AreEqual("A6*2", ws.Cells["B6"].Formula);
            }
        }

        [TestMethod]
        public void NameIsNotChangedWithoutTheAutoFilterSetting()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1:C5"].AutoFilter = true;

                ws.InsertRow(6, 2, 5, eRowCopySettings.Styles);

                Assert.AreEqual("A1:C5", ws.AutoFilter.Address.Address);
                Assert.AreEqual("$A$1:$C$5", ws.Names[FilterName].Address);
            }
        }
    }
}
