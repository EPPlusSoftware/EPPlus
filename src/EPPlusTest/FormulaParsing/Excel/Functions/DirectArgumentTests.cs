using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.Functions
{
    [TestClass]
    public class DirectArgumentTests : TestBase
    {
        private ExcelPackage _package;
        private ExcelWorksheet _sheet;

        [TestInitialize]
        public void Initialize()
        {
            _package = new ExcelPackage();
            _sheet = _package.Workbook.Worksheets.Add("Sheet1");
            _sheet.Cells["A1"].Value = 2;
            _sheet.Cells["A2"].Value = true;
            _sheet.Cells["A3"].Value = "abc";
            _sheet.Cells["A4"].Value = 4;
            _sheet.Cells["A5"].Value = "7";
            _sheet.Cells["A6"].Value = false;
            _sheet.Cells["C1:C2"].Style.Font.Bold = true;
            _sheet.Cells["D1"].Value = 1;
            _sheet.Cells["D2"].Value = ExcelErrorValue.Create(eErrorType.Div0);
            _package.Workbook.Names.Add("TextName", _sheet.Cells["A3"]);
            _package.Workbook.Names.Add("BlankName", _sheet.Cells["B1"]);
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }

        private object Calculate(string formula)
        {
            _sheet.Cells["H10"].Formula = formula;
            _sheet.Calculate();
            return _sheet.Cells["H10"].Value;
        }

        private void AssertNumber(double expected, string formula)
        {
            var result = Calculate(formula);
            Assert.IsNotInstanceOfType(result, typeof(ExcelErrorValue), $"{formula} returned {result}");
            Assert.AreEqual(expected, System.Convert.ToDouble(result), 1E-10, formula);
        }

        [TestMethod]
        [DataRow("AVERAGE(A1,A2)", 2)]
        [DataRow("AVERAGE(A1,A4,A2)", 3)]
        [DataRow("AVERAGE(A1,A3)", 2)]
        [DataRow("AVERAGE(A1,A5)", 2)]
        [DataRow("AVERAGE(A1:A2)", 2)]
        [DataRow("SUM(A1,A2)", 2)]
        [DataRow("SUMSQ(A1,A2)", 4)]
        [DataRow("SUMSQ(A1,A5)", 4)]
        [DataRow("SUMSQ(A1:A5)", 20)]
        [DataRow("AVERAGEA(A1,A3)", 1)]
        [DataRow("AVERAGEA(A1,A5)", 1)]
        [DataRow("AVERAGEA(A1,A2)", 1.5)]
        [DataRow("AVERAGEA(A1:A3)", 1)]
        [DataRow("COUNT(A1,A2)", 1)]
        [DataRow("COUNT(A1,A3,A5)", 1)]
        [DataRow("COUNT(A1:A5)", 2)]
        [DataRow("PRODUCT(A1,A6)", 2)]
        [DataRow("PRODUCT(A1,A5)", 2)]
        [DataRow("PRODUCT(A1:A6)", 8)]
        [DataRow("MIN(A1,A2)", 2)]
        [DataRow("MIN(A1,A3,A5)", 2)]
        [DataRow("MAX(A1,A5)", 2)]
        [DataRow("MAX(A6)", 0)]
        [DataRow("MEDIAN(A1,A2)", 2)]
        [DataRow("MEDIAN(A1,A3,A5)", 2)]
        [DataRow("LARGE(A1:A5,1)", 4)]
        [DataRow("SMALL(A1:A5,1)", 2)]
        [DataRow("VAR.P(A1,A2,A3)", 0)]
        [DataRow("STDEV.P(A1,A4,A2)", 1)]
        [DataRow("GEOMEAN(A1,A3)", 2)]
        [DataRow("HARMEAN(A1,A5)", 2)]
        [DataRow("DEVSQ(A1,A2,A4)", 2)]
        [DataRow("AVEDEV(A1,A2,A4)", 1)]
        [DataRow("MAXA(A6,A3)", 0)]
        [DataRow("MAXA(A2,A6)", 1)]
        [DataRow("MINA(A1,A3)", 0)]
        [DataRow("MINA(A1,A2)", 1)]
        [DataRow("MINA(A1,A5)", 0)]
        [DataRow("VARPA(A1,A3)", 1)]
        [DataRow("STDEVPA(A1,A5)", 1)]
        [DataRow("VARA(A1,A3)", 2)]
        [DataRow("STDEVA(A1,A3)", 1.4142135623730951)]
        public void LogicalValuesAndTextShouldFollowTheRulesForReferences(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("MIN(2,TRUE)", 1)]
        [DataRow("MAX(0.5,TRUE)", 1)]
        [DataRow("MAX(-1,FALSE)", 0)]
        [DataRow("MEDIAN(2,TRUE)", 1.5)]
        [DataRow("MEDIAN(FALSE)", 0)]
        [DataRow("VAR.P(2,TRUE)", 0.25)]
        [DataRow("VAR.S(2,TRUE)", 0.5)]
        [DataRow("VARP(2,TRUE)", 0.25)]
        [DataRow("VAR(TRUE,FALSE,TRUE)", 0.333333333333333)]
        [DataRow("STDEV.S(2,TRUE)", 0.7071067811865476)]
        [DataRow("STDEV.P(2,FALSE)", 1)]
        [DataRow("STDEV(TRUE,FALSE,TRUE)", 0.5773502691896258)]
        [DataRow("STDEVP(2,TRUE)", 0.5)]
        [DataRow("LARGE(TRUE,1)", 1)]
        [DataRow("SMALL(TRUE,1)", 1)]
        [DataRow("AVEDEV(2,TRUE)", 0.5)]
        [DataRow("DEVSQ(2,TRUE)", 0.5)]
        [DataRow("GEOMEAN(4,TRUE)", 2)]
        [DataRow("HARMEAN(TRUE,1)", 1)]
        [DataRow("AVERAGE(2,TRUE)", 1.5)]
        [DataRow("AVERAGEA(2,TRUE)", 1.5)]
        [DataRow("SUM(2,TRUE)", 3)]
        [DataRow("SUMSQ(2,TRUE)", 5)]
        [DataRow("PRODUCT(2,TRUE)", 2)]
        [DataRow("PRODUCT(2,FALSE)", 0)]
        [DataRow("COUNT(2,FALSE)", 2)]
        [DataRow("MAXA(0,TRUE)", 1)]
        [DataRow("MINA(2,TRUE)", 1)]
        public void LogicalValuesShouldBeConvertedWhenSuppliedDirectly(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("PRODUCT(2,\"3\")", 6)]
        [DataRow("PRODUCT(\"2\",A1:A2)", 4)]
        [DataRow("PRODUCT(\"1e2\")", 100)]
        [DataRow("SUMSQ(1,\"2\")", 5)]
        [DataRow("MEDIAN(1,2,\"3\")", 2)]
        [DataRow("MEDIAN(\"12\",\"11\",\"13\")", 12)]
        [DataRow("VAR.S(1,\"2\")", 0.5)]
        [DataRow("VAR.P(1,\"2\")", 0.25)]
        [DataRow("STDEV.S(1,\"2\")", 0.7071067811865476)]
        [DataRow("STDEV.P(1,\"2\")", 0.5)]
        [DataRow("GEOMEAN(\"47\")", 47)]
        [DataRow("HARMEAN(\"4\",4)", 4)]
        [DataRow("LARGE(\"2\",1)", 2)]
        [DataRow("SMALL(\"3\",1)", 3)]
        [DataRow("AVEDEV(1,\"2\")", 0.5)]
        [DataRow("DEVSQ(1,\"2\",{1,2},1)", 1.2)]
        [DataRow("KURT(3,{4,5},\"2\",3,4,5,6,4,7)", -0.15179963720841627)]
        [DataRow("MODE(\"1\",1,2)", 1)]
        [DataRow("MODE.SNGL(\"1\",1,2)", 1)]
        [DataRow("MAXA(1,\"2\")", 2)]
        [DataRow("MINA(2,\"1\")", 1)]
        [DataRow("MINA(4,\"-1\",TRUE)", -1)]
        [DataRow("MIN(5,\"4\")", 4)]
        [DataRow("MAX(5,\"6\")", 6)]
        [DataRow("AVERAGE(1,\"2\")", 1.5)]
        [DataRow("AVERAGEA(1,\"2\")", 1.5)]
        [DataRow("COUNT(1,\"2\")", 2)]
        [DataRow("COUNT(1,\"test\")", 1)]
        [DataRow("COUNT(\"2020-01-01\")", 1)]
        [DataRow("MEDIAN(1,2,{\"3\"})", 1.5)]
        [DataRow("SUMSQ(1,{\"2\",3})", 10)]
        public void NumericTextShouldBeConvertedWhenSuppliedDirectly(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("MIN(5,)", 0)]
        [DataRow("MIN(1,,2)", 0)]
        [DataRow("MAX(,-1)", 0)]
        [DataRow("MAX(1,)", 1)]
        [DataRow("MEDIAN(,)", 0)]
        [DataRow("MEDIAN(1,2,3,,)", 1)]
        [DataRow("AVERAGE(1,)", 0.5)]
        [DataRow("AVERAGE(A1:A2,)", 1)]
        [DataRow("AVERAGEA(1,)", 0.5)]
        [DataRow("COUNT(1,)", 2)]
        [DataRow("PRODUCT(5,)", 5)]
        [DataRow("SUM(1,,3)", 4)]
        [DataRow("SUMSQ(1,)", 1)]
        [DataRow("AVEDEV(1,)", 0.5)]
        [DataRow("DEVSQ(1,,3)", 4.666666666666667)]
        [DataRow("STDEV.P(1,)", 0.5)]
        [DataRow("STDEV.S(1,)", 0.7071067811865476)]
        [DataRow("VAR.S(1,)", 0.5)]
        [DataRow("MINA(1,)", 0)]
        [DataRow("MAXA(1,)", 1)]
        [DataRow("STDEVA(1,)", 0.7071067811865476)]
        [DataRow("VARA(1,)", 0.5)]
        [DataRow("VARPA(1,)", 0.25)]
        [DataRow("SKEW(3,,TRUE,-3)", -0.56)]
        [DataRow("SKEW.P(3,,TRUE,-3)", -0.32331615074619025)]
        [DataRow("KURT(3,,TRUE,-3)", 0.928)]
        [DataRow("AGGREGATE(4,,A1:A4)", 4)]
        [DataRow("AGGREGATE(7,,A1:A4)", 1.4142135623730951)]
        [DataRow("AGGREGATE(5,,A1:A4)", 2)]
        [DataRow("AGGREGATE(1,,A1:A4)", 3)]
        [DataRow("AGGREGATE(6,7,D1:D2)", 1)]
        [DataRow("AGGREGATE(12,7,D1:D2)", 1)]
        [DataRow("AGGREGATE(6,3,A1:A4)", 8)]
        public void OmittedArgumentsShouldBeZero(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("PRODUCT(B1:B2)", 0)]
        [DataRow("PRODUCT(B1)", 0)]
        [DataRow("PRODUCT(A2,A3)", 0)]
        [DataRow("MAXA(B1:B2)", 0)]
        [DataRow("MINA(B1:B2)", 0)]
        [DataRow("MAXA(B1)", 0)]
        [DataRow("MINA(A1,C1)", 2)]
        [DataRow("MINA(A1,C1:C2)", 2)]
        public void ShouldReturnResultWhenThereAreNoValues(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("MIN(5,INDEX(B1:B2,1))", 5)]
        [DataRow("MIN(5,INDEX(A1:A5,2))", 5)]
        [DataRow("MIN(5,OFFSET(A1,1,0))", 5)]
        [DataRow("MIN(5,INDIRECT(\"A2\"))", 5)]
        [DataRow("MIN(5,INDIRECT(\"B1\"))", 5)]
        [DataRow("MIN(5,IF(TRUE,A2))", 5)]
        [DataRow("MIN(5,IF(TRUE,B1))", 5)]
        [DataRow("MIN(5,CHOOSE(1,B1))", 5)]
        [DataRow("MIN(5,XLOOKUP(2,A1:A2,B1:B2))", 5)]
        [DataRow("MIN(5,TextName)", 5)]
        [DataRow("MIN(5,BlankName)", 5)]
        [DataRow("AVERAGE(5,OFFSET(B1,0,0))", 5)]
        [DataRow("AVERAGE(5,(A2))", 5)]
        [DataRow("AVERAGE(5,Sheet1!A2)", 5)]
        [DataRow("LET(x,A2,MIN(5,x))", 5)]
        [DataRow("LET(x,B1,MIN(5,x))", 5)]
        [DataRow("MIN(5,+A2)", 5)]
        public void ReferencesReturnedByFunctionsShouldNotBeHandledAsDirectArguments(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("PRODUCT(2,\"a\")", eErrorType.Value)]
        [DataRow("SUMSQ(1,\"test\")", eErrorType.Value)]
        [DataRow("MEDIAN(1,2,\"a\")", eErrorType.Value)]
        [DataRow("GEOMEAN(1,4,\"a\")", eErrorType.Value)]
        [DataRow("HARMEAN(1,4,\"a\")", eErrorType.Value)]
        [DataRow("MAXA(1,\"a\")", eErrorType.Value)]
        [DataRow("MINA(1,\"a\")", eErrorType.Value)]
        [DataRow("STDEVA(\"red\",1,2)", eErrorType.Value)]
        [DataRow("VARA(1,\"test\")", eErrorType.Value)]
        [DataRow("VARPA(1,\"test\")", eErrorType.Value)]
        [DataRow("STDEVPA(1,\"test\")", eErrorType.Value)]
        [DataRow("VAR.S(1,\"test\")", eErrorType.Value)]
        [DataRow("VAR.P(1,\"test\")", eErrorType.Value)]
        [DataRow("STDEV.S(1,\"test\")", eErrorType.Value)]
        [DataRow("STDEV.P(1,\"test\")", eErrorType.Value)]
        [DataRow("AVEDEV(1,\"test\")", eErrorType.Value)]
        [DataRow("DEVSQ(1,\"test\")", eErrorType.Value)]
        [DataRow("SMALL(\"Hello\",1)", eErrorType.Value)]
        [DataRow("LARGE(\"Hello\",1)", eErrorType.Value)]
        [DataRow("KURT(3,,TRUE,\"test\")", eErrorType.Value)]
        [DataRow("SKEW(3,,TRUE,\"test\")", eErrorType.Value)]
        [DataRow("SKEW.P(3,,TRUE,\"test\")", eErrorType.Value)]
        [DataRow("MODE.SNGL(3,,TRUE,\"test\")", eErrorType.Value)]
        [DataRow("MODE.MULT(3,,TRUE,\"test\")", eErrorType.Value)]
        [DataRow("MIN(1,\"a\")", eErrorType.Value)]
        [DataRow("MAX(1,\"a\")", eErrorType.Value)]
        [DataRow("SUM(1,\"a\")", eErrorType.Value)]
        [DataRow("AVERAGE(1,\"a\")", eErrorType.Value)]
        [DataRow("AVERAGEA(1,\"a\")", eErrorType.Value)]
        [DataRow("AVERAGEA(\"\",1)", eErrorType.Value)]
        [DataRow("MAXA(D1:D2)", eErrorType.Div0)]
        [DataRow("VARPA(D1:D2)", eErrorType.Div0)]
        [DataRow("PRODUCT(D1:D2)", eErrorType.Div0)]
        [DataRow("MEDIAN(D1:D2)", eErrorType.Div0)]
        [DataRow("AVERAGE(A2,A3)", eErrorType.Div0)]
        public void ShouldReturnError(string formula, eErrorType expected)
        {
            Assert.AreEqual(ExcelErrorValue.Create(expected), Calculate(formula), formula);
        }
    }
}
