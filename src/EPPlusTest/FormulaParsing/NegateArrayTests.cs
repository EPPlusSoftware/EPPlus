using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.FormulaParsing;
using System;

namespace EPPlusTest.FormulaParsing
{
    [TestClass]
    public class NegateArrayTests
    {
        private static ExcelPackage CreatePackage()
        {
            var package = new ExcelPackage();
            var ws = package.Workbook.Worksheets.Add("Sheet1");
            for (var row = 1; row <= 3; row++)
            {
                ws.Cells[row, 1].Value = row;
                ws.Cells[row, 2].Value = row * 10;
            }
            ws.Cells["C1"].Value = 1;
            ws.Cells["C2"].Value = ExcelErrorValue.Create(eErrorType.NA);
            ws.Cells["C3"].Value = 3;

            ws.Cells["L1"].Value = "Amount";
            ws.Cells["M1"].Value = "Calc";
            ws.Cells["N1"].Value = "Blank";
            for (var row = 2; row <= 4; row++)
            {
                ws.Cells[row, 12].Value = row * 100;
                ws.Cells[row, 13].Formula = $"L{row}+1";
            }
            ws.Tables.Add(ws.Cells["L1:N4"], "Sales");
            return package;
        }

        private static void AssertResult(object expected, object actual)
        {
            if (expected is string)
            {
                Assert.AreEqual(expected, actual?.ToString());
            }
            else
            {
                Assert.AreEqual(Convert.ToDouble(expected), Convert.ToDouble(actual));
            }
        }

        [DataTestMethod]
        [DataRow("SUM(-SEQUENCE(3))", -6, "SUM(SEQUENCE(3))", 6)]
        [DataRow("SUM(-SEQUENCE(3))", -6, "SUM(2*SEQUENCE(3))", 12)]
        [DataRow("SUM(-SEQUENCE(3))", -6, "MAX(SEQUENCE(3))", 3)]
        [DataRow("SUM(-SORT(A1:A3))", -6, "SUM(SORT(A1:A3))", 6)]
        [DataRow("SUM(-ABS(A1:A3))", -6, "SUM(ABS(A1:A3))", 6)]
        [DataRow("SUM(---SEQUENCE(3))", -6, "SUM(--SEQUENCE(3))", 6)]
        [DataRow("SUM(-(A:A*1))", -6, "SUM(A:A*1)", 6)]
        public void NegationShouldNotChangeArrayInOtherFormula(string formula1, double expected1, string formula2, double expected2)
        {
            using var package = CreatePackage();
            var ws = package.Workbook.Worksheets[0];
            ws.Cells["H1"].Formula = formula1;
            ws.Cells["H2"].Formula = formula2;
            ws.Calculate();

            Assert.AreEqual(expected1, ws.Cells["H1"].Value);
            Assert.AreEqual(expected2, ws.Cells["H2"].Value);
        }

        [DataTestMethod]
        [DataRow("SUM(-SEQUENCE(3))+SUM(SEQUENCE(3))", 0)]
        [DataRow("LET(x,SEQUENCE(3),SUM(-x)+SUM(x))", 0)]
        [DataRow("LET(x,SEQUENCE(3),SUM(-x)+SUM(-x))", -12)]
        [DataRow("LET(x,-SEQUENCE(3),SUM(-x)-SUM(x))", 12)]
        [DataRow("SUM(BYCOL(A1:B3,LAMBDA(c,SUM(-c)+MAX(c))))", -33)]
        [DataRow("SUMPRODUCT(--(A1:A3>1),-B1:B3)", -50)]
        [DataRow("LET(x,A1:A3*2,SUM(x)*10+SUM(-x))", 108)]
        [DataRow("LET(x,-(A1:A3*2),SUM(-x)*10+SUM(x))", 108)]
        [DataRow("LET(x,--(A1:A3>1),SUM(-x)*10+SUM(x))", -18)]
        [DataRow("LAMBDA(x,SUM(-x)*10+SUM(x))(A1:A3*2)", -108)]
        [DataRow("SUM(-(-(A1:A3*2)+1))", 9)]
        public void NegationShouldNotChangeArrayInSameFormula(string formula, double expected)
        {
            foreach (var cache in new[] { true, false })
            {
                using var package = CreatePackage();
                var ws = package.Workbook.Worksheets[0];
                ws.Cells["H1"].Formula = formula;
                ws.Calculate(new ExcelCalculationOption { CacheExpressions = cache });

                Assert.AreEqual(expected, ws.Cells["H1"].Value);
            }
        }

        [DataTestMethod]
        [DataRow("LET(x,SEQUENCE(3),SUM(-x)*2+SUM(x))", -6, -6, -6)]
        [DataRow("LET(x,A1,-x)", -1, -2, -3)]
        [DataRow("LET(x,A1,--x)", 1, 2, 3)]
        [DataRow("LET(x,A1,y,-x,x*10+y)", 9, 18, 27)]
        [DataRow("-LET(x,A1,x+1)", -2, -3, -4)]
        public void NegatedVariableShouldKeepSignInSharedFormula(string formula, double expected1, double expected2, double expected3)
        {
            using var package = CreatePackage();
            var ws = package.Workbook.Worksheets[0];
            ws.Cells["H1:H3"].Formula = formula;
            for (var i = 0; i < 2; i++)
            {
                ws.Calculate();

                Assert.AreEqual(expected1, ws.Cells["H1"].Value);
                Assert.AreEqual(expected2, ws.Cells["H2"].Value);
                Assert.AreEqual(expected3, ws.Cells["H3"].Value);
            }
        }

        [DataTestMethod]
        [DataRow("SUM(-Sales[Amount])", -900)]
        [DataRow("SUM(--Sales[Amount])", 900)]
        [DataRow("SUM(-Sales[Amount])+SUM(Sales[Amount])", 0)]
        [DataRow("SUMPRODUCT(-Sales[Amount],Sales[Amount])", -290000)]
        [DataRow("SUM(-Sales[Calc])", -903)]
        [DataRow("SUM(-Sales[Blank])", 0)]
        [DataRow("SUM(-Sales[#Data])", -1803)]
        [DataRow("-Sales[[#This Row],[Amount]]", -200)]
        [DataRow("5*-Sales[[#This Row],[Calc]]", -1005)]
        [DataRow("-Sales[[#This Row],[Blank]]", 0)]
        public void ShouldNegateTableReference(string formula, double expected)
        {
            using var package = CreatePackage();
            var ws = package.Workbook.Worksheets[0];
            ws.Cells["H2"].Formula = formula;
            ws.Calculate();

            Assert.AreEqual(expected, ws.Cells["H2"].Value);
        }

        [DataTestMethod]
        [DataRow("SUM(-A1:A4)", -6)]
        [DataRow("COUNT(-A1:A4)", 4)]
        [DataRow("INDEX(-A1:A4,4)", 0)]
        [DataRow("SUM(-C1:C3)", "#N/A")]
        [DataRow("COUNT(-C1:C3)", 2)]
        [DataRow("INDEX(-SORT(C1:C3),3)", "#N/A")]
        [DataRow("SUM(-L1:L4)", "#VALUE!")]
        public void ShouldNegateBlankCellsAndErrorsInRange(string formula, object expected)
        {
            using var package = CreatePackage();
            var ws = package.Workbook.Worksheets[0];
            ws.Cells["H1"].Formula = formula;
            ws.Calculate();

            AssertResult(expected, ws.Cells["H1"].Value);
        }
    }
}
