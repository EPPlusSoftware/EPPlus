using System;
using System.IO;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing
{
    [TestClass]
    public class DynamicArrayBlockedByFormulaTests
    {
        private static ExcelPackage CreatePackage(string[] formulas)
        {
            var package = new ExcelPackage();
            var ws = package.Workbook.Worksheets.Add("Sheet1");
            for (var row = 1; row <= 3; row++)
            {
                ws.Cells[row, 5].Value = row;
            }
            foreach (var formula in formulas)
            {
                var ix = formula.IndexOf('=');
                ws.Cells[formula.Substring(0, ix)].Formula = formula.Substring(ix + 1);
            }
            return package;
        }

        private static void AssertValues(ExcelWorksheet ws, string expected)
        {
            foreach (var item in expected.Split(';'))
            {
                var ix = item.IndexOf('=');
                var value = ws.Cells[item.Substring(0, ix)].Value;
                Assert.AreEqual(item.Substring(ix + 1), value == null ? "" : value.ToString(), item);
            }
        }

        [DataTestMethod]
        [DataRow("A1=SEQUENCE(3);A2=1+1+8", "A1=#SPILL!;A2=10;A3=")]
        [DataRow("A1=SEQUENCE(3);A3=1+1+8", "A1=#SPILL!;A2=;A3=10")]
        [DataRow("A1=SEQUENCE(3);A2=\"x\"&\"y\"", "A1=#SPILL!;A2=xy;A3=")]
        [DataRow("A1=SEQUENCE(3);A2=SUM(E1:E3)", "A1=#SPILL!;A2=6;A3=")]
        [DataRow("A1=SEQUENCE(3);A2=NA()", "A1=#SPILL!;A2=#N/A;A3=")]
        [DataRow("A1=SEQUENCE(3);A2=A1+1", "A1=#SPILL!;A2=#SPILL!;A3=")]
        [DataRow("A1=SEQUENCE(2,2);B2=1+1+8", "A1=#SPILL!;A2=;B1=;B2=10")]
        [DataRow("A1=SEQUENCE(1,3);C1=1+1+8", "A1=#SPILL!;B1=;C1=10")]
        [DataRow("A1=E1:E3*2;A2=1+1+8", "A1=#SPILL!;A2=10;A3=")]
        [DataRow("A1=SORT(E1:E3);A2=1+1+8", "A1=#SPILL!;A2=10;A3=")]
        [DataRow("A1=SEQUENCE(3);A2=1+1+8;C1=A2*2", "A1=#SPILL!;A2=10;C1=20")]
        [DataRow("A1=SEQUENCE(3);A3=SEQUENCE(2)", "A1=#SPILL!;A2=;A3=1;A4=2")]
        [DataRow("A1=SEQUENCE(3);A2=SEQUENCE(1,2)", "A1=#SPILL!;A2=1;B2=2;A3=")]
        [DataRow("A1=SEQUENCE(3);A2=1+1+8;C1=SUM(A1:A3)", "A1=#SPILL!;A2=10;C1=#SPILL!")]
        [DataRow("A1=SEQUENCE(3);A2=1+1+8;C1=MAX(A1:A3)", "A1=#SPILL!;A2=10;C1=#SPILL!")]
        [DataRow("A1=SEQUENCE(3);A2=1+1+8;C1=COUNT(A1:A3)", "A1=#SPILL!;A2=10;C1=1")]
        // The formula is next to the array.
        [DataRow("A1=SEQUENCE(3);A4=1+1+8", "A1=1;A2=2;A3=3;A4=10")]
        [DataRow("A1=SEQUENCE(3);B2=1+1+8", "A1=1;A2=2;A3=3;B2=10")]
        [DataRow("A1=SEQUENCE(3);C1=SUM(A1:A3)", "A1=1;A2=2;A3=3;C1=6")]
        public void ArrayShouldNotOverwriteFormula(string formulas, string expected)
        {
            var list = formulas.Split(';');
            foreach (var order in new[] { list, Enumerable.Reverse(list).ToArray() })
            {
                using var package = CreatePackage(order);
                var ws = package.Workbook.Worksheets[0];
                for (var i = 0; i < 2; i++)
                {
                    ws.Calculate();
                    AssertValues(ws, expected);
                    foreach (var formula in list)
                    {
                        var ix = formula.IndexOf('=');
                        Assert.AreEqual(formula.Substring(ix + 1), ws.Cells[formula.Substring(0, ix)].Formula);
                    }
                }
            }
        }

        [TestMethod]
        public void BlockingFormulaShouldBeKeptWhenSaved()
        {
            using var package = CreatePackage(new[] { "A1=SEQUENCE(3)", "A2=1+1+8", "C1=SUM(A1:A3)" });
            package.Workbook.Calculate();
            using var package2 = new ExcelPackage(new MemoryStream(package.GetAsByteArray()));
            var ws = package2.Workbook.Worksheets[0];
            Assert.AreEqual("1+1+8", ws.Cells["A2"].Formula);
            Assert.AreEqual("SUM(A1:A3)", ws.Cells["C1"].Formula);
            AssertValues(ws, "A1=#SPILL!;A2=10;C1=#SPILL!");
        }

        [DataTestMethod]
        [DataRow("SEQUENCE(5)", "1+1", 4, 0)]
        [DataRow("SEQUENCE(5)", null, 4, 0)]
        [DataRow("SEQUENCE(4,3)", "1+1", 3, 2)]
        public void SpillErrorShouldHaveOffsetToLastCellInRange(string formula, string blockingFormula, int rowOffset, int columnOffset)
        {
            using var package = CreatePackage(new[] { "A1=" + formula });
            var ws = package.Workbook.Worksheets[0];
            if (blockingFormula == null)
            {
                ws.Cells["A2"].Value = 1;
            }
            else
            {
                ws.Cells["A2"].Formula = blockingFormula;
            }
            ws.Calculate();
            using var package2 = new ExcelPackage(new MemoryStream(package.GetAsByteArray()));
            foreach (var p in new[] { package, package2 })
            {
                var error = (ExcelSpillErrorValue)p.Workbook.Worksheets[0].Cells["A1"].Value;
                Assert.AreEqual(rowOffset, error.SpillRowOffset);
                Assert.AreEqual(columnOffset, error.SpillColOffset);
            }
        }

        [TestMethod]
        public void ArrayShouldSpillWhenBlockingFormulaIsRemoved()
        {
            using var package = CreatePackage(new[] { "A1=SEQUENCE(3)", "A2=1+1+8" });
            var ws = package.Workbook.Worksheets[0];
            ws.Calculate();
            AssertValues(ws, "A1=#SPILL!");
            ws.Cells["A2"].Clear();
            ws.Calculate();
            AssertValues(ws, "A1=1;A2=2;A3=3");
        }
    }
}
