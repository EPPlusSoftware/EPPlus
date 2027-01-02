using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.Functions.RefAndLookup
{
    [TestClass]
    public class LookupIndexOutsideTableTests
    {
        private static object Calculate(string formula, string referringCell = null)
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Sheet1");
                for (var i = 1; i <= 5; i++)
                {
                    //A1:C5 for VLOOKUP and A10:E12 for HLOOKUP
                    for (var j = 0; j < 3; j++)
                    {
                        var value = i * System.Math.Pow(10, j);
                        sheet.Cells[i, j + 1].Value = value;
                        sheet.Cells[j + 10, i].Value = value;
                    }
                }
                if (referringCell != null) sheet.Cells[referringCell].Formula = "H1";
                sheet.Cells["H1"].Formula = formula;
                sheet.Calculate();
                return sheet.Cells["H1"].Value;
            }
        }

        [DataTestMethod]
        [DataRow("VLOOKUP(2,A1:C5,5,FALSE)", "E2")]
        [DataRow("VLOOKUP(2,A1:C5,5,TRUE)", "E4")]
        [DataRow("HLOOKUP(2,A10:E12,5,FALSE)", "B14")]
        [DataRow("HLOOKUP(2,A10:E12,5,TRUE)", "D14")]
        public void CellOutsideTheTableIsNotACircularReference(string formula, string referringCell)
        {
            Assert.AreEqual(ExcelErrorValue.Create(eErrorType.Ref), Calculate(formula, referringCell));
        }

        [TestMethod]
        public void CellInsideTheTableIsACircularReference()
        {
            Assert.ThrowsException<OfficeOpenXml.FormulaParsing.Exceptions.CircularReferenceException>(() => Calculate("VLOOKUP(2,A1:C5,3,FALSE)", "C2"));
        }

        [DataTestMethod]
        [DataRow("VLOOKUP(2,A1:C5,4,FALSE)")]
        [DataRow("VLOOKUP(2,A1:C5,5.9,TRUE)")]
        [DataRow("VLOOKUP(2,A1:C5,16384,FALSE)")]
        [DataRow("VLOOKUP(2,A1:C5,16385,TRUE)")]
        [DataRow("VLOOKUP(2,A1:C5,2147483647,FALSE)")]
        [DataRow("VLOOKUP(2,A:C,5,FALSE)")]
        [DataRow("HLOOKUP(2,A10:E12,4,FALSE)")]
        [DataRow("HLOOKUP(2,A10:E12,1048576,FALSE)")]
        [DataRow("HLOOKUP(2,A10:E12,1048577,TRUE)")]
        [DataRow("HLOOKUP(2,A10:E12,2147483647,FALSE)")]
        public void IndexOutsideTheTableIsRef(string formula)
        {
            Assert.AreEqual(ExcelErrorValue.Create(eErrorType.Ref), Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("VLOOKUP(2,A1:C5,0,FALSE)")]
        [DataRow("VLOOKUP(2,A1:C5,-1,TRUE)")]
        [DataRow("HLOOKUP(2,A10:E12,0,FALSE)")]
        [DataRow("HLOOKUP(2,A10:E12,-1,TRUE)")]
        public void IndexBelowOneIsValue(string formula)
        {
            Assert.AreEqual(ExcelErrorValue.Create(eErrorType.Value), Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("VLOOKUP(99,A1:C5,3,FALSE)")]
        [DataRow("VLOOKUP(99,A1:C5,4,FALSE)")]
        [DataRow("VLOOKUP(99,A1:C5,0,FALSE)")]
        [DataRow("VLOOKUP(0,A1:C5,4,TRUE)")]
        [DataRow("VLOOKUP(0,A1:C5,-1,TRUE)")]
        [DataRow("HLOOKUP(99,A10:E12,3,FALSE)")]
        [DataRow("HLOOKUP(99,A10:E12,4,FALSE)")]
        [DataRow("HLOOKUP(99,A10:E12,0,FALSE)")]
        [DataRow("HLOOKUP(0,A10:E12,4,TRUE)")]
        [DataRow("HLOOKUP(0,A10:E12,-1,TRUE)")]
        public void NoMatchIsNAForAnyIndex(string formula)
        {
            Assert.AreEqual(ExcelErrorValue.Create(eErrorType.NA), Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("VLOOKUP(2,A3:C5,4,FALSE)", eErrorType.Ref)]
        [DataRow("VLOOKUP(2,A3:C5,4,TRUE)", eErrorType.Ref)]
        [DataRow("VLOOKUP(2,A3:C5,0,FALSE)", eErrorType.Value)]
        [DataRow("VLOOKUP(99,A3:C5,4,FALSE)", eErrorType.NA)]
        [DataRow("HLOOKUP(2,A3:C5,4,FALSE)", eErrorType.Ref)]
        [DataRow("HLOOKUP(2,A3:C5,4,TRUE)", eErrorType.Ref)]
        [DataRow("HLOOKUP(2,A3:C5,0,FALSE)", eErrorType.Value)]
        [DataRow("HLOOKUP(99,A3:C5,4,FALSE)", eErrorType.NA)]
        public void SearchedCellsWithFormulasAreCalculatedFirst(string formula, eErrorType expected)
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Sheet1");
                sheet.Cells["A1"].Formula = formula;
                sheet.Cells["A3"].Formula = "F1+1";
                sheet.Cells["A4"].Formula = "F1+2";
                sheet.Cells["B3"].Formula = "F1+2";
                sheet.Cells["A5"].Formula = "F1+3";
                sheet.Cells["C3"].Formula = "F1+3";
                sheet.Calculate();
                Assert.AreEqual(ExcelErrorValue.Create(expected), sheet.Cells["A1"].Value);
            }
        }

        [DataTestMethod]
        [DataRow("VLOOKUP(2,A1:C5,3,FALSE)", 200d)]
        [DataRow("VLOOKUP(2,A1:C5,3.9,FALSE)", 200d)]
        [DataRow("VLOOKUP(99,A1:C5,3,TRUE)", 500d)]
        [DataRow("HLOOKUP(2,A10:E12,3,FALSE)", 200d)]
        [DataRow("HLOOKUP(99,A10:E12,3,TRUE)", 500d)]
        public void IndexInsideTheTable(string formula, double expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }
    }
}
