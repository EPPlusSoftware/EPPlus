using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using System.IO;
using System.Linq;

namespace EPPlusTest.FormulaParsing
{
    [TestClass]
    public class IntersectionOperatorTests : TestBase
    {
        private static ExcelPackage CreatePackage()
        {
            var package = new ExcelPackage();
            var ws = package.Workbook.Worksheets.Add("Sheet1");
            package.Workbook.Worksheets.Add("Other");
            for (var row = 1; row <= 3; row++)
            {
                ws.Cells[row, 1].Value = row;
                ws.Cells[row, 2].Value = row * 10;
            }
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
                Assert.AreEqual(System.Convert.ToDouble(expected), System.Convert.ToDouble(actual));
            }
        }

        [DataTestMethod]
        [DataRow("SUM(Sheet1!A1:A3 Sheet1!A2:B3)", 5)]
        [DataRow("SUM('Sheet1'!A1:A3 'Sheet1'!A2:B3)", 5)]
        [DataRow("SUM(Sheet1!A1:A3   Sheet1!A2:B3)", 5)]
        [DataRow("COUNT(Sheet1!A1:A3 Sheet1!A2:B3)", 2)]
        [DataRow("SUMIF(Sheet1!A1:A3 Sheet1!A2:B3,\">2\")", 3)]
        [DataRow("SUM(Sheet1!A1:B3 Sheet1!A2:B3 Sheet1!B1:B3)+1", 51)]
        [DataRow("(Sheet1!A1:A3 Sheet1!A2:B2)*10", 20)]
        [DataRow("SUM(OFFSET(Sheet1!A1,0,0,3,1) Sheet1!A2:B3)", 5)]
        [DataRow("SUM(Sheet1!A:A Sheet1!2:3)", 5)]
        [DataRow("SUM(Sheet1!A2:B3 Sheet1!A:A)", 5)]
        [DataRow("SUM(Sheet1!A1:A2 Sheet1!B1:B2)", "#NULL!")]
        [DataRow("SUM(Sheet1!B1:B2 Sheet1!A1:A2)", "#NULL!")]
        [DataRow("SUM(#REF! Sheet1!A1:A3)", "#REF!")]
        [DataRow("SUM(Sheet1!A1:A3 , Sheet1!B1:B3)", 66)]
        [DataRow("SUM(Sheet1!A1:A3 * Sheet1!B1:B3)", 140)]
        public void ShouldIntersectRangesWithWorksheetName(string formula, object expected)
        {
            using var package = CreatePackage();
            package.Workbook.Worksheets["Sheet1"].Cells["F10"].Formula = formula;
            package.Workbook.Worksheets["Other"].Cells["F10"].Formula = formula;
            package.Workbook.Calculate();

            AssertResult(expected, package.Workbook.Worksheets["Sheet1"].Cells["F10"].Value);
            AssertResult(expected, package.Workbook.Worksheets["Other"].Cells["F10"].Value);
        }

        [DataTestMethod]
        [DataRow("SUM(A1:A3 Sheet1!A2:B3)", 5)]
        [DataRow("SUM(A1:A3 (A2:B3))", 5)]
        [DataRow("SUM(A:A 2:3)", 5)]
        [DataRow("SUM(A3:B3 A1:B1)", "#NULL!")]
        [DataRow("SUM(A1:B1 A3:B3)", "#NULL!")]
        [DataRow("SUM(B1:B3 A1:A3)", "#NULL!")]
        [DataRow("SUM(A1:A3 Other!A2:B3)", "#VALUE!")]
        public void ShouldIntersectRangesOnTheSameWorksheet(string formula, object expected)
        {
            using var package = CreatePackage();
            var ws = package.Workbook.Worksheets["Sheet1"];
            ws.Cells["F10"].Formula = formula;
            ws.Calculate();

            AssertResult(expected, ws.Cells["F10"].Value);
        }

        [DataTestMethod]
        [DataRow("SUM(Sheet1!A1:A3 Sheet1!A2:B3)", "SUM(Sheet1!A1:A4 Sheet1!A3:B4)", 5)]
        [DataRow("SUM('Sheet1'!A1:A3 'Sheet1'!A2:B3)", "SUM('Sheet1'!A1:A4 'Sheet1'!A3:B4)", 5)]
        [DataRow("SUM(A1:A3 Sheet1!A2:B3)", "SUM(A1:A4 Sheet1!A3:B4)", 5)]
        [DataRow("SUM(A1:A3 (A2:B3))", "SUM(A1:A4 (A3:B4))", 5)]
        [DataRow("SUM(A:A 2:3)", "SUM(A:A 3:4)", 5)]
        [DataRow("SUM(Sheet1!A:A Sheet1!A2:B3)", "SUM(Sheet1!A:A Sheet1!A3:B4)", 5)]
        public void ShouldKeepIntersectionWhenRowIsInserted(string formula, string expectedFormula, double expected)
        {
            using var package = CreatePackage();
            var ws = package.Workbook.Worksheets["Sheet1"];
            ws.Cells["F10"].Formula = formula;
            ws.InsertRow(2, 1);
            ws.Calculate();

            Assert.AreEqual(expectedFormula, ws.Cells["F11"].Formula);
            Assert.AreEqual(expected, ws.Cells["F11"].Value);
        }

        [TestMethod]
        public void ShouldKeepIntersectionWhenRowIsDeleted()
        {
            using var package = CreatePackage();
            var ws = package.Workbook.Worksheets["Sheet1"];
            ws.Cells["F10"].Formula = "SUM(Sheet1!A1:A3 Sheet1!A2:B3)";
            ws.Cells["G10"].Formula = "(Sheet1!A1:A3 Sheet1!A2:B2)*10";
            ws.DeleteRow(2, 1);
            ws.Calculate();

            Assert.AreEqual("SUM(Sheet1!A1:A2 Sheet1!A2:B2)", ws.Cells["F9"].Formula);
            Assert.AreEqual(3d, ws.Cells["F9"].Value);
            Assert.AreEqual("(Sheet1!A1:A2 Sheet1!#REF!)*10", ws.Cells["G9"].Formula);
            AssertResult("#REF!", ws.Cells["G9"].Value);
        }

        [DataTestMethod]
        [DataRow("SUM(A1:A3 A2:B3)", "SUM(A1:A4 A3:B4)", "SUM(A1:A3 A2:B3)")]
        [DataRow("SUM(Sheet1!A1:A3 Sheet1!A2:B3)", "SUM(Sheet1!A1:A4 Sheet1!A3:B4)", "SUM('New name'!A1:A3 'New name'!A2:B3)")]
        public void ShouldKeepIntersectionWhenCellsAreInsertedOrWorksheetIsRenamed(string formula, string inserted, string renamed)
        {
            using var package = CreatePackage();
            var ws = package.Workbook.Worksheets["Sheet1"];
            ws.Cells["F10"].Formula = formula;
            ws.Cells["A2:B2"].Insert(eShiftTypeInsert.Down);
            Assert.AreEqual(inserted, ws.Cells["F10"].Formula);

            ws.Cells["F10"].Formula = formula;
            ws.Name = "New name";
            Assert.AreEqual(renamed, ws.Cells["F10"].Formula);
        }

        [TestMethod]
        public void ShouldKeepIntersectionWhenCopiedSharedOrConvertedToR1C1()
        {
            using var package = CreatePackage();
            var ws = package.Workbook.Worksheets["Sheet1"];
            ws.Cells["F10:F11"].Formula = "SUM(Sheet1!A1:A3 A2:B3)";
            Assert.AreEqual("SUM(Sheet1!A2:A4 A3:B4)", ws.Cells["F11"].Formula);

            ws.Cells["F10"].Copy(ws.Cells["G12"]);
            Assert.AreEqual("SUM(Sheet1!B3:B5 B4:C5)", ws.Cells["G12"].Formula);

            ws.Cells["H1"].Formula = "SUM(Sheet1!A1:A3 A2:B3)";
            Assert.AreEqual("SUM(Sheet1!RC[-7]:R[2]C[-7] R[1]C[-7]:R[2]C[-6])", ws.Cells["H1"].FormulaR1C1);
            ws.Cells["I1"].FormulaR1C1 = ws.Cells["H1"].FormulaR1C1;
            Assert.AreEqual("SUM(Sheet1!B1:B3 B2:C3)", ws.Cells["I1"].Formula);
        }

        [DataTestMethod]
        [DataRow("SUM(Sheet1!A1:A3 OFFSET(Sheet1!A2,0,0,2,2))")]
        [DataRow("SUM(Sheet1!A1:A3 Sheet1!A2:B3)")]
        public void ShouldKeepIntersectionWhenSaved(string formula)
        {
            using var package = CreatePackage();
            package.Workbook.Worksheets["Sheet1"].Cells["F10"].Formula = formula;
            using var package2 = new ExcelPackage(new MemoryStream(package.GetAsByteArray()));
            var ws = package2.Workbook.Worksheets["Sheet1"];
            ws.Calculate();

            Assert.AreEqual(formula, ws.Cells["F10"].Formula);
            Assert.AreEqual(5d, ws.Cells["F10"].Value);
        }

        [DataTestMethod]
        [DataRow("SUM(A1:A3 A2:B3)")]
        [DataRow("SUM(A1:A3   'Sheet1'!A2:B3)")]
        [DataRow("SUM(A1:A3  (A2:B3))")]
        [DataRow("SUM(A1:A3  Sheet1!A2:B3 , A:A  2:3)")]
        [DataRow("SUM(A1:A3  #REF!)")]
        public void ShouldNotChangeNumberOfSpacesWhenWhitespaceIsKept(string formula)
        {
            var tokens = SourceCodeTokenizer.Default_KeepWhiteSpaces.Tokenize(formula);

            Assert.AreEqual(formula, string.Concat(tokens.Select(t => t.Value)));
        }
    }
}
