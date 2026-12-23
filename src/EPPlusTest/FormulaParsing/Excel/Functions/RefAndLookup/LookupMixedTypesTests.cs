using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.Functions.RefAndLookup
{
    [TestClass]
    public class LookupMixedTypesTests : TestBase
    {
        private ExcelPackage _package;
        private ExcelWorksheet _sheet;

        [TestInitialize]
        public void Initialize()
        {
            _package = new ExcelPackage();
            _sheet = _package.Workbook.Worksheets.Add("Sheet1");
            SetColumn("A", 1, 2, 3, 4, 5);
            SetColumn("B", "Item 1", "Item 2", "Item 3", "Item 4", "Item 5");
            SetColumn("C", "Name", 10, 20, "Total", 30);
            SetColumn("D", 1, 2, 2, 2, 5);
            SetColumn("E", 1, 2, true);
            SetColumn("F", "one", "two", "yes");
            SetColumn("G", 9, "x", 5, 5, null, ExcelErrorValue.Create(eErrorType.Div0), 1);
            SetColumn("H", "TRUE", true, 7);
            for (var i = 0; i < 5; i++)
            {
                _sheet.Cells[1, i + 17].Value = _sheet.Cells[i + 1, 3].Value;
                _sheet.Cells[2, i + 17].Value = "Col " + (i + 1);
            }
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }

        private void SetColumn(string column, params object[] values)
        {
            for (var i = 0; i < values.Length; i++)
            {
                _sheet.Cells[column + (i + 1)].Value = values[i];
            }
        }

        private object Calculate(string formula)
        {
            _sheet.Cells["K1"].Formula = formula;
            _sheet.Calculate();
            var result = _sheet.Cells["K1"].Value;
            return result is ExcelErrorValue ? result.ToString() : result;
        }

        [DataTestMethod]
        [DataRow("VLOOKUP(\"x\",A1:B5,2)", "#N/A")]
        [DataRow("VLOOKUP(\"3\",A1:B5,2)", "#N/A")]
        [DataRow("VLOOKUP(TRUE,A1:B5,2)", "#N/A")]
        [DataRow("VLOOKUP(99,A1:B5,2)", "Item 5")]
        [DataRow("VLOOKUP(\"x\",A:B,2)", "#N/A")]
        [DataRow("HLOOKUP(9E+99,Q1:U2,2)", "Col 5")]
        [DataRow("HLOOKUP(\"zzz\",Q1:U2,2)", "Col 4")]
        [DataRow("HLOOKUP(TRUE,Q1:U2,2)", "#N/A")]
        [DataRow("LOOKUP(\"x\",A1:A5,B1:B5)", "#N/A")]
        [DataRow("LOOKUP(9E+99,C1:C5)", 30)]
        [DataRow("LOOKUP(\"zzz\",C1:C5)", "Total")]
        [DataRow("LOOKUP(9E+99,C:C)", 30)]
        [DataRow("LOOKUP(2,1/(A1:A5<4),B1:B5)", "Item 3")]
        public void ApproximateMatchSkipsCellsOfOtherTypes(string formula, object expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("MATCH(\"x\",A1:A5)", "#N/A")]
        [DataRow("MATCH(0,A1:A5)", "#N/A")]
        [DataRow("MATCH(1,Z1:Z5)", "#N/A")]
        [DataRow("MATCH(3,A1:A5)", 3)]
        [DataRow("MATCH(9E+99,C1:C5)", 5)]
        [DataRow("MATCH(9E+99,C:C)", 5)]
        [DataRow("MATCH(25,C1:C5)", 3)]
        [DataRow("MATCH(2,D1:D5)", 4)]
        [DataRow("MATCH(TRUE,E1:E3)", 3)]
        [DataRow("MATCH(5,G1:G7,-1)", 3)]
        [DataRow("MATCH(3,G1:G7,-1)", 4)]
        [DataRow("MATCH(10,G1:G7,-1)", "#N/A")]
        public void ApproximateMatchReturnsPosition(string formula, object expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("VLOOKUP(TRUE,E1:F3,2,FALSE)", "yes")]
        [DataRow("VLOOKUP(1,E1:F3,2,FALSE)", "one")]
        [DataRow("MATCH(TRUE,E1:E3,0)", 3)]
        [DataRow("MATCH(1,E3:E3,0)", "#N/A")]
        [DataRow("MATCH(TRUE,H1:H3,0)", 2)]
        [DataRow("XMATCH(TRUE,E1:E3)", 3)]
        [DataRow("XLOOKUP(TRUE,E1:E3,F1:F3)", "yes")]
        [DataRow("XMATCH(1,H1:H3,1)", 3)]
        public void LogicalValuesOnlyMatchLogicalValues(string formula, object expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [TestMethod]
        public void RepeatedLookupsInTheSameRangeReturnTheSameResults()
        {
            _sheet.Cells["M1"].Value = "Header";
            for (var row = 2; row <= 500; row++)
            {
                _sheet.Cells[row, 13].Value = row;
            }
            _sheet.Cells["N1:N3"].Formula = "MATCH(\"x\",M$1:M$500)";
            _sheet.Cells["O1:O3"].Formula = "MATCH(400,M$1:M$500)";
            _sheet.Calculate();
            Assert.AreEqual(1, _sheet.Cells["N3"].Value);
            Assert.AreEqual(400, _sheet.Cells["O3"].Value);

            _sheet.Cells["M500"].Value = "Total";
            _sheet.Calculate();
            Assert.AreEqual(500, _sheet.Cells["N3"].Value);
        }

        [TestMethod]
        public void LookupInValuesThatAreCalculatedLater()
        {
            _sheet.Cells["K2:K3"].Formula = "MATCH(\"x\",M1:M500)";
            for (var row = 1; row < 500; row++)
            {
                _sheet.Cells[row, 13].Value = row;
            }
            _sheet.Cells["M500"].Formula = "\"To\"&\"tal\"";
            _sheet.Calculate();
            Assert.AreEqual(500, _sheet.Cells["K2"].Value);
        }
    }
}
