using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System;

namespace EPPlusTest.FormulaParsing
{
    [TestClass]
    public class DynamicArraySpillTests : TestBase
    {
        private ExcelPackage _package;
        private ExcelWorksheet _sheet;

        [TestInitialize]
        public void Initialize()
        {
            _package = new ExcelPackage();
            _sheet = _package.Workbook.Worksheets.Add("Sheet1");
            _sheet.Cells["C1"].Value = 10;
            _sheet.Cells["C2"].Value = 20;
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }

        // A1 is calculated before the array in B3 spills into C3.
        [DataTestMethod]
        [DataRow("SUM(C1:C5)", 33d)]
        [DataRow("SUM(C1:C5)+SUM(C1:C5)", 66d)]
        [DataRow("COUNTA(C1:C5)", 3d)]
        [DataRow("MIN(C1:C5)", 3d)]
        [DataRow("AVERAGE(C1:C5)", 11d)]
        [DataRow("MATCH(3,C1:C5,0)", 3d)]
        [DataRow("VLOOKUP(3,C1:C5,1,FALSE)", 3d)]
        [DataRow("SUMPRODUCT(C1:C5*1)", 33d)]
        [DataRow("SUMIF(C1:C5,\"<15\")", 13d)]
        [DataRow("COUNTIFS(C1:C5,\"<15\")", 2d)]
        [DataRow("ROUND(SUM(C1:C5)/2,0)", 17d)]
        [DataRow("IF(COUNT(C1:C5)>2,SUM(C1:C5),0)", 33d)]
        [DataRow("SUM(OFFSET(C1,0,0,5,1))", 33d)]
        [DataRow("SUM(C1,C3)", 13d)]
        [DataRow("C3+0", 3d)]
        public void FormulaShouldBeUpdatedWhenArraySpillsIntoItsRange(string formula, double expected)
        {
            _sheet.Cells["A1"].Formula = formula;
            _sheet.Cells["B3"].Formula = "SEQUENCE(1,2,2)";
            _sheet.Calculate();

            Assert.AreEqual(expected, Convert.ToDouble(_sheet.Cells["A1"].Value));
        }

        [TestMethod]
        public void DependentFormulasShouldBeUpdated()
        {
            _sheet.Cells["A1"].Formula = "SUM(C1:C5)";
            _sheet.Cells["A2"].Formula = "SUM(A1:A1)*2";
            _sheet.Cells["A3"].Formula = "SUM(A1:A2)";
            _sheet.Cells["B3"].Formula = "SEQUENCE(1,2,2)";
            _sheet.Calculate();

            Assert.AreEqual(33d, _sheet.Cells["A1"].Value);
            Assert.AreEqual(66d, _sheet.Cells["A2"].Value);
            Assert.AreEqual(99d, _sheet.Cells["A3"].Value);
        }

        [TestMethod]
        public void SeveralArraysInTheSameRange()
        {
            _sheet.Cells["A1"].Formula = "SUM(C1:D8)";
            _sheet.Cells["B3"].Formula = "SEQUENCE(2,2,2)";
            _sheet.Cells["B6"].Formula = "SEQUENCE(1,3,6)";
            _sheet.Calculate();

            Assert.AreEqual(53d, _sheet.Cells["A1"].Value);
        }

        [TestMethod]
        public void FormulaOnAnotherWorksheetShouldBeUpdated()
        {
            var sheet2 = _package.Workbook.Worksheets.Add("Sheet2");
            _package.Workbook.Worksheets.MoveToStart("Sheet2");
            sheet2.Cells["A1"].Formula = "SUM(Sheet1!C1:C5)";
            _sheet.Cells["B3"].Formula = "SEQUENCE(1,2,2)";
            _package.Workbook.Calculate();

            Assert.AreEqual(33d, sheet2.Cells["A1"].Value);
        }

        [TestMethod]
        public void SameResultWhenCalculatedTwice()
        {
            _sheet.Cells["A1"].Formula = "SUM(C1:C5)";
            _sheet.Cells["B3"].Formula = "SEQUENCE(1,2,2)";
            _sheet.Calculate();
            _sheet.Calculate();

            Assert.AreEqual(33d, _sheet.Cells["A1"].Value);
        }
    }
}
