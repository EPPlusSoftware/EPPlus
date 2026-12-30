using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing
{
    [TestClass]
    public class ArrayConstantOperandTests
    {
        private static ExcelPackage CreatePackage()
        {
            var package = new ExcelPackage();
            var ws = package.Workbook.Worksheets.Add("Sheet1");
            for (var row = 1; row <= 3; row++)
            {
                ws.Cells[row, 1].Value = row;
                ws.Cells[row, 2].Value = row * 10;
                ws.Cells[row, 3].Value = ((char)('a' + row - 1)).ToString();
                ws.Cells[row + 1, 26].Value = row * 100;
            }
            ws.Cells["Z1"].Value = "Amount";
            ws.Tables.Add(ws.Cells["Z1:Z4"], "Sales");
            return package;
        }

        private static void AssertFormula(string formula, object expected)
        {
            using var package = CreatePackage();
            var ws = package.Workbook.Worksheets[0];
            ws.Cells["J5"].Formula = formula;
            // The array constant must not be changed by the first calculation.
            for (var i = 0; i < 2; i++)
            {
                ws.Calculate();
                if (expected is int number)
                {
                    Assert.AreEqual((double)number, System.Convert.ToDouble(ws.Cells["J5"].Value), 1E-9);
                }
                else
                {
                    Assert.AreEqual(expected, ws.Cells["J5"].Value);
                }
            }
        }

        [DataTestMethod]
        [DataRow("SUMPRODUCT((A1:A3={1,3})*B1:B3)", 40)]
        [DataRow("SUMPRODUCT((A1:A3={1,3})*1)", 2)]
        [DataRow("SUMPRODUCT((C1:C3={\"a\",\"c\"})*(A1:A3>1)*B1:B3)", 30)]
        [DataRow("SUM(IF(A1:A3={1,3},B1:B3,0))", 40)]
        [DataRow("SUM(A1:A3*{1,2})", 18)]
        [DataRow("SUM(A1:A3*{1,-2})", -6)]
        [DataRow("SUM(A1:B3+{1,2})", 75)]
        [DataRow("SUM(A1:A2*{1,2;3,4})", 17)]
        [DataRow("SUM(3*{1,2})", 9)]
        [DataRow("SUM({1;2;3}*{1,2})", 18)]
        [DataRow("INDEX(A1:A3*{1,2},2,2)", 4)]
        [DataRow("SUM(1+2*{1,2}+3)", 14)]
        [DataRow("SUM(10-{1,2}-{3,4})", 10)]
        [DataRow("SUM(SUMIFS(B1:B3,A1:A3,{1,3}),4*{1,2})", 52)]
        [DataRow("SUM(Sales[[#Data],[Amount]]*{1,2})", 1800)]
        [DataRow("LET(x,2*{1,2},SUM(x))", 6)]
        [DataRow("SUM(MAP(A1:A3,LAMBDA(x,SUM(x*{1,2}))))", 18)]
        [DataRow("SUM(IFERROR(1*{#N/A,2},5))", 7)]
        [DataRow("CONCAT(\"x\"&{\"a\",\"b\"}&\"y\")", "xayxby")]
        [DataRow("OR(A2={1,2},A1=9)", true)]
        public void ShouldSupportArrayConstantAfterOperator(string formula, object expected)
        {
            AssertFormula(formula, expected);
        }

        [DataTestMethod]
        [DataRow("SUM({1,2}*A1:A3)", 18)]
        [DataRow("SUM(A1:A3*{1;2;3})", 14)]
        [DataRow("SUM(A1:A3*({1,2}))", 18)]
        public void ShouldSupportArrayConstantInOtherPositions(string formula, object expected)
        {
            AssertFormula(formula, expected);
        }

        [DataTestMethod]
        [DataRow("SUM(-{1,2})", -3)]
        [DataRow("SUM(-{1;2})", -3)]
        [DataRow("-{5}", -5)]
        [DataRow("SUM(-({1,2}))", -3)]
        [DataRow("SUM(-{1,2}+1)", -1)]
        [DataRow("SUM(2*-{1,2})", -6)]
        [DataRow("SUM(5--{1,2})", 13)]
        [DataRow("SUM(---{1,2})", -3)]
        [DataRow("SUM(-{-1,2},3)", 2)]
        [DataRow("SUMPRODUCT(--(C1:C3={\"a\",\"c\"}))", 2)]
        [DataRow("SUM(--{TRUE,FALSE})", 1)]
        [DataRow("SUM(IFERROR(-{#N/A,1},5))", 4)]
        public void ShouldNegateArrayConstant(string formula, object expected)
        {
            AssertFormula(formula, expected);
        }
    }
}
