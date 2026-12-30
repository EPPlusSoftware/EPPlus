using System;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.Functions
{
    [TestClass]
    public class CriteriaNumberFormatsTests
    {
        private ExcelPackage _package;
        private ExcelWorksheet _sheet;

        [TestInitialize]
        public void Initialize()
        {
            _package = new ExcelPackage();
            _sheet = _package.Workbook.Worksheets.Add("Sheet1");
            var numbers = new[] { -0.1, 0.04, 0.06, 0.25, 3, -5, -0.03 };
            var texts = new[] { "6%", "abc%", "(5)", "- 5", "5%%", "abc" };
            for (var i = 0; i < numbers.Length; i++)
            {
                _sheet.Cells[i + 1, 1].Value = numbers[i];
                _sheet.Cells[i + 1, 2].Value = (i + 1) * 10;
            }
            for (var i = 0; i < texts.Length; i++)
            {
                _sheet.Cells[i + 1, 3].Value = texts[i];
            }
            _sheet.Cells["C7"].Value = 0.06;
            _sheet.Cells["E1"].Value = "v";
            _sheet.Cells["E2"].Value = ">5%";
            _sheet.Cells["F1"].Value = "v";
            for (var i = 0; i < numbers.Length; i++)
            {
                _sheet.Cells[i + 2, 6].Value = numbers[i];
            }
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }

        private void AssertFormula(string formula, double expected)
        {
            _sheet.Cells["H10"].Formula = formula;
            _sheet.Calculate();
            Assert.AreEqual(expected, Convert.ToDouble(_sheet.Cells["H10"].Value), 1E-10);
        }

        [DataTestMethod]
        [DataRow("COUNTIF(A1:A5,\">5%\")", 3)]
        [DataRow("COUNTIF(A1:A5,\"<5%\")", 2)]
        [DataRow("COUNTIF(A1:A5,\"25%\")", 1)]
        [DataRow("COUNTIF(A1:A5,\"<>25%\")", 4)]
        [DataRow("COUNTIF(A:A,\">5%\")", 3)]
        [DataRow("COUNTIFS(A1:A5,\">5%\",A1:A5,\"<50%\")", 2)]
        [DataRow("SUMIF(A1:A5,\">5%\",B1:B5)", 120)]
        [DataRow("SUMIFS(B1:B5,A1:A5,\">5%\")", 120)]
        [DataRow("AVERAGEIF(A1:A5,\">5%\",B1:B5)", 40)]
        [DataRow("AVERAGEIFS(B1:B5,A1:A5,\">5%\")", 40)]
        [DataRow("MAXIFS(B1:B5,A1:A5,\"<5%\")", 20)]
        [DataRow("MINIFS(B1:B5,A1:A5,\">5%\")", 30)]
        [DataRow("DCOUNT(F1:F8,\"v\",E1:E2)", 3)]
        public void PercentageShouldBeComparedAsNumber(string formula, double expected)
        {
            AssertFormula(formula, expected);
        }

        [DataTestMethod]
        [DataRow("-3%", 1)]
        [DataRow("- 3%", 1)]
        [DataRow("-%3", 1)]
        [DataRow("%-3", 1)]
        [DataRow("(3%)", 1)]
        [DataRow("(3)%", 1)]
        [DataRow("%25", 1)]
        [DataRow("25 %", 1)]
        [DataRow("+25%", 1)]
        [DataRow("+ 3", 1)]
        [DataRow("(5)", 1)]
        [DataRow("( 5 )", 1)]
        [DataRow("- 5", 1)]
        [DataRow(">(5)", 6)]
        [DataRow(">- 5", 6)]
        [DataRow(">=-5%", 5)]
        [DataRow("-(5)", 0)]
        [DataRow("(-5)", 0)]
        [DataRow("25%%", 0)]
        [DataRow("%25%", 0)]
        [DataRow(">5%%", 0)]
        [DataRow("%", 0)]
        [DataRow("abc%", 0)]
        public void ShouldReadNumberFormats(string criteria, double expected)
        {
            AssertFormula("COUNTIF(A1:A7,\"" + criteria + "\")", expected);
        }

        [DataTestMethod]
        [DataRow("6%", 2)]
        [DataRow("=6%", 2)]
        [DataRow("<>6%", 6)]
        [DataRow(">=6%", 1)]
        [DataRow("-5", 2)]
        [DataRow("abc%", 1)]
        [DataRow("5%%", 1)]
        public void TextInCellsShouldOnlyEqualNumber(string criteria, double expected)
        {
            AssertFormula("COUNTIF(C1:C7,\"" + criteria + "\")", expected);
        }
    }
}
