using System;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.Functions.RefAndLookup
{
    [TestClass]
    public class LookupExactMatchTypeTests
    {
        private ExcelPackage _package;
        private ExcelWorksheet _sheet;

        [TestInitialize]
        public void Initialize()
        {
            _package = new ExcelPackage();
            _sheet = _package.Workbook.Worksheets.Add("Sheet1");
            var values = new object[] { "abc", "1", 1, true, "TRUE", null, "#N/A" };
            for (var row = 1; row <= 3; row++)
            {
                _sheet.Cells[row, 1].Value = row;
                _sheet.Cells[row, 2].Value = row == 3 ? "abc" : row.ToString();
                _sheet.Cells[row, 3].Value = "r" + row;
                _sheet.Cells[1, row + 4].Value = row;
                _sheet.Cells[2, row + 4].Value = "c" + row;
            }
            for (var row = 1; row <= values.Length; row++)
            {
                _sheet.Cells[row, 9].Value = values[row - 1];
            }
            _sheet.Cells["I6"].Formula = "NA()";
            _sheet.Cells["J1"].Value = new DateTime(2024, 3, 4);
            _sheet.Cells["J2"].Value = new DateTime(2024, 3, 5);
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }

        private void AssertFormula(string formula, object expected)
        {
            _sheet.Cells["L10"].Formula = formula;
            _sheet.Calculate();
            var value = _sheet.Cells["L10"].Value;
            if (expected is int number)
            {
                Assert.AreEqual((double)number, Convert.ToDouble(value));
            }
            else
            {
                Assert.AreEqual(expected, value.ToString());
            }
        }

        [DataTestMethod]
        [DataRow("MATCH(\"1\",A1:A3,0)")]
        [DataRow("VLOOKUP(\"1\",A1:C3,3,FALSE)")]
        [DataRow("HLOOKUP(\"1\",E1:G2,2,FALSE)")]
        [DataRow("XMATCH(\"1\",A1:A3,2)")]
        [DataRow("XMATCH(\"1\",A1:A3,2,-1)")]
        [DataRow("XLOOKUP(\"1\",A1:A3,C1:C3,NA(),2)")]
        [DataRow("MATCH(\"1\",A:A,0)")]
        [DataRow("MATCH(A2&\"\",A1:A3,0)")]
        public void TextShouldNotMatchNumber(string formula)
        {
            AssertFormula(formula, "#N/A");
        }

        [DataTestMethod]
        [DataRow("MATCH(1,B1:B3,0)")]
        [DataRow("VLOOKUP(2,B1:C3,2,FALSE)")]
        [DataRow("XMATCH(1,B1:B3,2)")]
        [DataRow("MATCH(1,B:B,0)")]
        [DataRow("MATCH(1,A1:A3&\"\",0)")]
        public void NumberShouldNotMatchText(string formula)
        {
            AssertFormula(formula, "#N/A");
        }

        [DataTestMethod]
        [DataRow("MATCH(\"1\",I1:I7,0)", 2)]
        [DataRow("MATCH(1,I1:I7,0)", 3)]
        [DataRow("MATCH(TRUE,I1:I7,0)", 4)]
        [DataRow("MATCH(\"TRUE\",I1:I7,0)", 5)]
        [DataRow("MATCH(\"#N/A\",I1:I7,0)", 7)]
        [DataRow("XMATCH(\"1\",I1:I7,2,-1)", 2)]
        [DataRow("VLOOKUP(1,{\"1\",\"text\";1,\"number\"},2,FALSE)", "number")]
        public void ShouldFindValueOfSameTypeInMixedRange(string formula, object expected)
        {
            AssertFormula(formula, expected);
        }

        [DataTestMethod]
        [DataRow("MATCH(\"2\",B1:B3,0)", 2)]
        [DataRow("MATCH(2,A1:A3,0)", 2)]
        [DataRow("MATCH(--B2,A1:A3,0)", 2)]
        [DataRow("MATCH(A2&\"\",B1:B3,0)", 2)]
        [DataRow("HLOOKUP(2,E1:G2,2,FALSE)", "c2")]
        [DataRow("MATCH(\"a*\",B1:B3,0)", 3)]
        [DataRow("MATCH(\"*\",A1:A3,0)", "#N/A")]
        [DataRow("MATCH(\"ABC\",B1:B3,0)", 3)]
        [DataRow("MATCH(DATE(2024,3,5),J1:J2,0)", 2)]
        [DataRow("MATCH(45356,J1:J2,0)", 2)]
        [DataRow("MATCH(J2,J1:J2,0)", 2)]
        public void ShouldMatchValuesOfSameType(string formula, object expected)
        {
            AssertFormula(formula, expected);
        }

        [DataTestMethod]
        [DataRow("XMATCH({2},A1:A3,2)", "2")]
        [DataRow("XMATCH(UNIQUE(A2:A2),A1:A3,2)", "2")]
        [DataRow("XMATCH(FILTER(A1:A3,A1:A3=2),A1:A3,2)", "2")]
        [DataRow("XMATCH(FILTER(A1:A3,A1:A3=1),I1:I7,2)", "3")]
        [DataRow("XMATCH({1;\"1\";TRUE},I1:I7,2)", "3,2,4")]
        [DataRow("XMATCH(A2:A3,A1:A3)", "2,3")]
        [DataRow("XMATCH(A2:A3,A1:A3,2)", "2,3")]
        [DataRow("XMATCH(A1:A3,B1:B3,2)", "#N/A,#N/A,#N/A")]
        [DataRow("SUM(XMATCH(A1:A3,A1:A3))", "6")]
        public void XMatchShouldHandleArrayAsLookupValue(string formula, string expected)
        {
            _sheet.Cells["L10"].Formula = formula;
            _sheet.Calculate();
            var values = expected.Split(',');
            for (var i = 0; i < values.Length; i++)
            {
                Assert.AreEqual(values[i], _sheet.Cells[10 + i, 12].Value.ToString());
            }
            Assert.IsNull(_sheet.Cells[10 + values.Length, 12].Value);
        }

        [DataTestMethod]
        [DataRow("COUNTIF(A1:A3,\"1\")", 1)]
        [DataRow("COUNTIF(B1:B3,1)", 1)]
        [DataRow("SUMIF(B1:B3,2,A1:A3)", 2)]
        public void CriteriaShouldStillMatchTextAndNumbers(string formula, int expected)
        {
            AssertFormula(formula, expected);
        }
    }
}
