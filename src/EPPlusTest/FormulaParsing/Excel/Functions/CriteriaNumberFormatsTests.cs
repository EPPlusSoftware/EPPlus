using System;
using System.Globalization;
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
        [DataRow("1.1%", 0.011, 1)]
        [DataRow("<>1.1%", 0.011, 0)]
        [DataRow(">=1.1%", 0.011, 1)]
        [DataRow(">1.1%", 0.011, 0)]
        [DataRow("<1.1%", 0.011, 0)]
        [DataRow("12.3%", 0.123, 1)]
        [DataRow("-12.3%", -0.123, 1)]
        [DataRow("(99.9%)", -0.999, 1)]
        [DataRow("11E-1%", 0.011, 1)]
        public void PercentageWithDecimalsShouldEqualNumber(string criteria, double value, double expected)
        {
            var culture = CultureInfo.CurrentCulture;
            try
            {
                CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
                _sheet.Cells["G1"].Value = value;
                AssertFormula("COUNTIF(G1,\"" + criteria + "\")", expected);
            }
            finally
            {
                CultureInfo.CurrentCulture = culture;
            }
        }

        [DataTestMethod]
        [DataRow("COUNTIF(G1:G3,1.1%)", 3)]
        [DataRow("COUNTIF(G1:G3,1.1/100)", 3)]
        [DataRow("COUNTIF(G1:G3,G2)", 3)]
        [DataRow("COUNTIF(G1:G3,\"<>\"&G2)", 0)]
        [DataRow("COUNTIF(G1:G3,\">\"&G1)", 0)]
        [DataRow("COUNTIF(G1:G3,\">=\"&G2)", 3)]
        [DataRow("COUNTIFS(G1:G3,G2)", 3)]
        [DataRow("SUMIF(G4,0.3,B1)", 10)]
        [DataRow("SUMIFS(B1:B3,G1:G3,G1)", 60)]
        [DataRow("COUNTIF(G4,0.3)", 1)]
        [DataRow("COUNTIF(G5,1)", 0)]
        [DataRow("COUNTIF(G5,\">1\")", 1)]
        public void NumbersShouldBeComparedWith15Digits(string formula, double expected)
        {
            _sheet.Cells["G1"].Value = 0.011;
            _sheet.Cells["G2"].Formula = "1.1%";
            _sheet.Cells["G3"].Formula = "1.1/100";
            _sheet.Cells["G4"].Formula = "0.1+0.2";
            _sheet.Cells["G5"].Value = 1.00000000000001;
            AssertFormula(formula, expected);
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
