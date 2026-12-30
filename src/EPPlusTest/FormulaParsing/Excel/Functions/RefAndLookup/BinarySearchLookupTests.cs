using System;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.Functions.RefAndLookup
{
    [TestClass]
    public class BinarySearchLookupTests
    {
        private ExcelPackage _package;
        private ExcelWorksheet _sheet;

        [TestInitialize]
        public void Initialize()
        {
            _package = new ExcelPackage();
            _sheet = _package.Workbook.Worksheets.Add("Sheet1");
            SetColumn(1, 1, 2, 3, 5, 8);
            SetColumn(2, 8, 5, 3, 2, 1);
            SetColumn(3, "r1", "r2", "r3", "r4", "r5");
            SetColumn(4, 1, 2, 2, 2, 3);
            SetColumn(5, 3, 2, 2, 2, 1);
            SetColumn(6, "apple", "banana", "cherry", "date", "fig");
            SetColumn(7, 1, 2, "a", "b", true);
            SetColumn(8, 1, 2, null, 5, 8);
            SetColumn(9, null, null, null, 2, 4, 6);
            for (var row = 1; row <= 6; row++)
            {
                _sheet.Cells[20, row].Value = _sheet.Cells[row, 9].Value;
                _sheet.Cells[21, row].Value = _sheet.Cells[row, 2].Value;
            }
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }

        private void SetColumn(int column, params object[] values)
        {
            for (var i = 0; i < values.Length; i++)
            {
                _sheet.Cells[i + 1, column].Value = values[i];
            }
        }

        private void AssertFormula(string formula, string expected)
        {
            _sheet.Cells["L10"].Formula = formula;
            _sheet.Calculate();
            Assert.AreEqual(expected, _sheet.Cells["L10"].Value.ToString());
        }

        [DataTestMethod]
        [DataRow("XMATCH(1,A1:A5,0,2)", "1")]
        [DataRow("XMATCH(3,A1:A5,0,2)", "3")]
        [DataRow("XMATCH(8,A1:A5,0,2)", "5")]
        [DataRow("XMATCH(4,A1:A5,0,2)", "#N/A")]
        [DataRow("XMATCH(3,B1:B5,0,-2)", "3")]
        [DataRow("XMATCH(\"BANANA\",F1:F5,0,2)", "2")]
        [DataRow("XMATCH(5,A21:E21,0,-2)", "2")]
        [DataRow("XMATCH(3,A:A,0,2)", "3")]
        [DataRow("XMATCH(3,A1:A5*1,0,2)", "3")]
        [DataRow("SUM(XMATCH(A1:A5,A1:A5,0,2))", "15")]
        [DataRow("XLOOKUP(5,A1:A5,C1:C5,\"none\",0,2)", "r4")]
        [DataRow("XLOOKUP(2.5,A1:A5,C1:C5,\"none\",0,2)", "none")]
        [DataRow("XLOOKUP(0,A1:A5,C1:C5,\"none\",0,2)", "none")]
        [DataRow("XLOOKUP(2.5,B1:B5,C1:C5,\"none\",0,-2)", "none")]
        [DataRow("XLOOKUP(2.5,A1:A5,C1:C5,,0,2)", "#N/A")]
        public void ExactMatch(string formula, string expected)
        {
            AssertFormula(formula, expected);
        }

        [DataTestMethod]
        [DataRow("XMATCH(3,A1:A5,-1,2)", "3")]
        [DataRow("XMATCH(4,A1:A5,-1,2)", "3")]
        [DataRow("XMATCH(0,A1:A5,-1,2)", "#N/A")]
        [DataRow("XMATCH(4,A1:A5,1,2)", "4")]
        [DataRow("XMATCH(9,A1:A5,1,2)", "#N/A")]
        [DataRow("XMATCH(2.5,B1:B5,-1,-2)", "4")]
        [DataRow("XMATCH(9,B1:B5,-1,-2)", "1")]
        [DataRow("XMATCH(2.5,B1:B5,1,-2)", "3")]
        [DataRow("XMATCH(0,B1:B5,1,-2)", "5")]
        [DataRow("XMATCH(9,B1:B5,1,-2)", "#N/A")]
        [DataRow("XLOOKUP(2.5,B1:B5,C1:C5,\"none\",-1,-2)", "r4")]
        [DataRow("XLOOKUP(0,B1:B5,C1:C5,\"none\",1,-2)", "r5")]
        public void NextSmallerOrLarger(string formula, string expected)
        {
            AssertFormula(formula, expected);
        }

        [DataTestMethod]
        [DataRow("XMATCH(2,D1:D5,0,2)", "2")]
        [DataRow("XMATCH(2,E1:E5,0,-2)", "4")]
        [DataRow("XLOOKUP(2,D1:D5,C1:C5,\"none\",0,2)", "r2")]
        public void EqualValues(string formula, string expected)
        {
            AssertFormula(formula, expected);
        }

        [DataTestMethod]
        [DataRow("XMATCH(\"b\",G1:G5,0,2)", "4")]
        [DataRow("XMATCH(TRUE,G1:G5,0,2)", "5")]
        [DataRow("XMATCH(TRUE,A1:A5,0,2)", "#N/A")]
        [DataRow("XMATCH(\"3\",A1:A5,0,2)", "#N/A")]
        [DataRow("XMATCH(5,H1:H5,0,2)", "#N/A")]
        [DataRow("XMATCH(4,H1:H5,-1,2)", "2")]
        [DataRow("XMATCH(6,B20:F20,0,2)", "5")]
        [DataRow("XMATCH(5,B20:F20,-1,2)", "4")]
        [DataRow("XMATCH(4,I1:I6,0,2)", "#N/A")]
        public void MixedTypesAndBlankCells(string formula, string expected)
        {
            AssertFormula(formula, expected);
        }

        [DataTestMethod]
        [DataRow("XMATCH(\"b*\",F1:F5,2,2)")]
        [DataRow("XLOOKUP(\"b*\",F1:F5,C1:C5,\"none\",2,-2)")]
        public void WildcardShouldReturnValueError(string formula)
        {
            AssertFormula(formula, "#VALUE!");
        }
    }
}
