using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.Functions
{
    [TestClass]
    public class CriteriaLogicalValuesTests : TestBase
    {
        private static object Calculate(string formula)
        {
            using var package = new ExcelPackage();
            var sheet = package.Workbook.Worksheets.Add("Sheet1");
            sheet.Cells["A1"].Value = true;
            sheet.Cells["A2"].Value = false;
            sheet.Cells["A3"].Value = "TRUE";
            sheet.Cells["A4"].Value = 1;
            sheet.Cells["A5"].Value = 5;
            sheet.Cells["A6"].Value = true;
            // A7 is blank
            for (var row = 1; row <= 7; row++)
            {
                sheet.Cells[row, 2].Value = row * 10;
            }
            sheet.Cells["D1"].Formula = formula;
            sheet.Calculate();
            return sheet.Cells["D1"].Value;
        }

        [DataTestMethod]
        [DataRow("COUNTIF(A1:A7,TRUE)", 2d)]
        [DataRow("COUNTIF(A1:A7,\"true\")", 2d)]
        [DataRow("COUNTIF(A1:A7,\"=TRUE\")", 2d)]
        [DataRow("COUNTIF(A1:A7,A2&\"\")", 1d)]
        [DataRow("COUNTIF(A1:A7,\"<>TRUE\")", 5d)]
        [DataRow("COUNTIF(A1:A7,\">FALSE\")", 2d)]
        [DataRow("COUNTIF(A1:A7,\"<=FALSE\")", 1d)]
        [DataRow("COUNTIF(A3,TRUE)", 0d)]
        [DataRow("COUNTIFS(A1:A7,TRUE)", 2d)]
        [DataRow("COUNTIFS(A1:A7,\"<>TRUE\")", 5d)]
        [DataRow("SUMIF(A1:A7,TRUE,B1:B7)", 70d)]
        [DataRow("SUMIFS(B1:B7,A1:A7,TRUE)", 70d)]
        [DataRow("AVERAGEIF(A1:A7,TRUE,B1:B7)", 35d)]
        [DataRow("AVERAGEIFS(B1:B7,A1:A7,TRUE)", 35d)]
        [DataRow("MAXIFS(B1:B7,A1:A7,FALSE)", 20d)]
        [DataRow("MINIFS(B1:B7,A1:A7,TRUE)", 10d)]
        public void LogicalCriteriaShouldOnlyMatchLogicalValues(string formula, double expected)
        {
            Assert.AreEqual(expected, System.Convert.ToDouble(Calculate(formula)));
        }

        [DataTestMethod]
        [DataRow("COUNTIF(A1:A7,1)", 1d)]
        [DataRow("COUNTIF(A1:A7,\">0\")", 2d)]
        [DataRow("COUNTIF(A1:A7,\"<>1\")", 6d)]
        [DataRow("COUNTIF(A1:A7,\"T*\")", 1d)]
        [DataRow("COUNTIFS(A1:A7,1)", 1d)]
        [DataRow("COUNTIFS(A1:A7,\"<>1\")", 6d)]
        [DataRow("SUMIF(A1:A7,1,B1:B7)", 40d)]
        [DataRow("SUMIFS(B1:B7,A1:A7,\">0\")", 90d)]
        [DataRow("AVERAGEIF(A1:A7,1,B1:B7)", 40d)]
        [DataRow("MAXIFS(B1:B7,A1:A7,1)", 40d)]
        public void NumericAndTextCriteriaShouldNotMatchLogicalValues(string formula, double expected)
        {
            Assert.AreEqual(expected, System.Convert.ToDouble(Calculate(formula)));
        }
    }
}
