using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using System;

namespace EPPlusTest.FormulaParsing.IntegrationTests
{
    [TestClass]
    public class NumberComparisonTests : TestBase
    {
        private ExcelPackage _package;
        private ExcelWorksheet _sheet;

        [TestInitialize]
        public void Initialize()
        {
            _package = new ExcelPackage();
            _sheet = _package.Workbook.Worksheets.Add("Sheet1");
            _sheet.Cells["A1"].Value = 0.1;
            _sheet.Cells["A2"].Value = 0.2;
            _sheet.Cells["A3"].Value = 0.3;
            _sheet.Cells["B1"].Formula = "0.1+0.2";
            _sheet.Cells["B2"].Formula = "0.1*6";
            _sheet.Cells["B3"].Value = 1;
            _sheet.Cells["C1"].Value = 0.3;
            _sheet.Cells["C2"].Value = 0.6;
            _sheet.Cells["C3"].Value = 2;
            _sheet.Cells["D1"].Formula = "2^1023*1.1";
            _sheet.Cells["D2"].Value = 3104456336297573;
            _sheet.Cells["D3"].Value = 2905304330648.195;
            _sheet.Cells["D4"].Value = 2012240246625.105;
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }

        [DataTestMethod]
        [DataRow("0.1+0.2=0.3", true)]
        [DataRow("0.1+0.2<>0.3", false)]
        [DataRow("0.1+0.2>0.3", false)]
        [DataRow("0.1+0.2>=0.3", true)]
        [DataRow("0.3<0.1+0.2", false)]
        [DataRow("0.3>=0.1+0.2", true)]
        [DataRow("-(0.1+0.2)=-0.3", true)]
        [DataRow("4.35*100=435", true)]
        [DataRow("SUM(A1:A2)=A3", true)]
        [DataRow("IF(A1+A2=A3,\"OK\",\"DIFF\")", "OK")]
        [DataRow("SUMPRODUCT(--(B1:B3=C1:C3))", 2d)]
        [DataRow("SUMPRODUCT(--(B1:B3>C1:C3))", 0d)]
        [DataRow("SUM(FILTER(C1:C3,B1:B3=0.3,0))", 0.3)]
        [DataRow("SWITCH(0.1+0.2,0.3,\"a\",\"b\")", "a")]
        [DataRow("SWITCH(0.3,0.1+0.2,\"a\",\"b\")", "a")]
        [DataRow("SWITCH(1.00000000000001,1,\"a\",\"b\")", "b")]
        [DataRow("EXACT(0.1+0.2,0.3)", true)]
        [DataRow("EXACT(1.00000000000001,1)", false)]
        [DataRow("COUNTIF(B1:B3,0.3)", 1d)]
        public void NumbersShouldBeComparedWith15Digits(string formula, object expected)
        {
            AssertFormula(formula, expected);
        }

        [DataTestMethod]
        [DataRow("1.00000000000001=1", false)]
        [DataRow("1.00000000000001>1", true)]
        [DataRow("1E-20=0", false)]
        [DataRow("(0.1+0.2-0.3)=0", false)]
        [DataRow("\"0.3\"=0.1+0.2", false)]
        [DataRow("ISNA(MATCH(0.1+0.2,{0.3},0))", true)]
        [DataRow("XLOOKUP(0.1+0.2,{0.3},{\"x\"},\"none\")", "none")]
        [DataRow("DELTA(0.1+0.2,0.3)", 0d)]
        [DataRow("GESTEP(0.3,0.1+0.2)", 0d)]
        public void DifferentNumbersShouldNotBeEqual(string formula, object expected)
        {
            AssertFormula(formula, expected);
        }

        [DataTestMethod]
        [DataRow("2^1022*1.1=2^1022*(1.1+2^-52)", true)]
        [DataRow("2^1022*1.8=2^1022*(1.8+2^-52)", true)]
        [DataRow("2^1023*1.1=2^1023*(1.1+2^-52)", false)]
        [DataRow("2^1023*(2-2^-52)=2^1023*(2-2^-51)", false)]
        [DataRow("2^1023*(2-2^-52)>2^1023*(2-2^-51)", true)]
        [DataRow("SWITCH(2^1023*1.1,2^1023*(1.1+2^-52),1,0)", 1d)]
        [DataRow("COUNTIF(D1,2^1023*(1.1+2^-52))", 1d)]
        [DataRow("2^-1020*1.1=2^-1020*(1.1+2^-52)", true)]
        public void LargeAndSmallNumbersShouldBeCompared(string formula, object expected)
        {
            AssertFormula(formula, expected);
        }

        [DataTestMethod]
        [DataRow("MROUND(D2,0.01)", 3104456336297573d)]
        [DataRow("MROUND(D2,1)", 3104456336297573d)]
        [DataRow("ROUND(D2,0)", 3104456336297570d)]
        [DataRow("ROUNDDOWN(D3,2)", 2905304330648.19)]
        [DataRow("CEILING(D4,0.01)", 2012240246625.11)]
        public void LargeNumbersShouldBeRounded(string formula, object expected)
        {
            AssertFormula(formula, expected);
        }

        [DataTestMethod]
        [DataRow(0.30000000000000004, 0.3)]
        [DataRow(-0.30000000000000004, -0.3)]
        [DataRow(123.45600000000002, 123.456)]
        [DataRow(4500.000000000002, 4500)]
        [DataRow(9999999999.999987, 9999999999.99999)]
        [DataRow(999999999999999.9, 1E15)]
        [DataRow(400000000000000.5, 400000000000001)]
        [DataRow(1.2345678901234567E-12, 1.23456789012346E-12)]
        [DataRow(3.0000000000000004E+22, 3E+22)]
        [DataRow(0d, 0d)]
        [DataRow(8.262610174561317E+307, 8.26261017456132E+307)]
        [DataRow(1.1662240855322339E+308, 1.16622408553223E+308)]
        [DataRow(3.0000000000000004E-300, 3E-300)]
        [DataRow(double.MaxValue, double.MaxValue)]
        [DataRow(1.79769313486231E+308, 1.79769313486231E+308)]
        [DataRow(1.797693134862308E+308, 1.79769313486231E+308)]
        [DataRow(double.MinValue, double.MinValue)]
        public void RoundToSignificantFigShouldRoundTo15Digits(double number, double expected)
        {
            Assert.AreEqual(expected, RoundingHelper.RoundToSignificantFig(number, 15));
        }

        private void AssertFormula(string formula, object expected)
        {
            _sheet.Cells["H1"].Formula = formula;
            _sheet.Calculate();
            var actual = _sheet.Cells["H1"].Value;
            Assert.AreEqual(expected, expected is double ? Convert.ToDouble(actual) : actual);
        }
    }
}
