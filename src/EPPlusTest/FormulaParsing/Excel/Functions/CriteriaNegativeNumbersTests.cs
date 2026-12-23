using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System;

namespace EPPlusTest.FormulaParsing.Excel.Functions
{
    [TestClass]
    public class CriteriaNegativeNumbersTests : TestBase
    {
        [DataTestMethod]
        [DataRow("COUNTIF(A2:A6,\">-5\")", 3d)]
        [DataRow("COUNTIF(A2:A6,\"<-5\")", 1d)]
        [DataRow("COUNTIF(A2:A6,\">\"&A3)", 3d)]
        [DataRow("COUNTIFS(A2:A6,\">-5\")", 3d)]
        [DataRow("SUMIF(A2:A6,\">-5\")", 15d)]
        [DataRow("SUMIFS(B2:B6,A2:A6,\">-5\")", 12d)]
        [DataRow("AVERAGEIF(A2:A6,\">-5\")", 5d)]
        [DataRow("AVERAGEIFS(B2:B6,A2:A6,\">-5\")", 4d)]
        [DataRow("MAXIFS(B2:B6,A2:A6,\"<-1\")", 2d)]
        [DataRow("MINIFS(B2:B6,A2:A6,\">-5\")", 3d)]
        [DataRow("DSUM(A1:B6,\"Amount\",D1:D2)", 12d)]
        public void MatchesNumbers(string formula, double expected)
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Sheet1");
                sheet.Cells["A1"].Value = "Value";
                sheet.Cells["B1"].Value = "Amount";
                for (var i = 0; i < 5; i++)
                {
                    sheet.Cells[i + 2, 1].Value = -10 + i * 5;
                    sheet.Cells[i + 2, 2].Value = i + 1;
                }
                sheet.Cells["D1"].Value = "Value";
                sheet.Cells["D2"].Value = ">-5";
                sheet.Cells["F1"].Formula = formula;
                sheet.Calculate();
                Assert.AreEqual(expected, Convert.ToDouble(sheet.Cells["F1"].Value));
            }
        }
    }
}
