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
        [DataRow("SUM(A1,A2)", 2)]
        [DataRow("SUMSQ(A1,A2)", 4)]
        [DataRow("SUMSQ(A1,A5)", 4)]
        [DataRow("AVERAGEA(A1,A3)", 1)]
        [DataRow("AVERAGEA(A1,A5)", 1)]
        [DataRow("AVERAGEA(A1:A3)", 1)]
        [DataRow("COUNT(A1,A2)", 1)]
        [DataRow("PRODUCT(A1,A6)", 2)]
        [DataRow("MEDIAN(A1,A3,A5)", 2)]
        [DataRow("MAXA(A2,A6)", 1)]
        [DataRow("MINA(A1,A5)", 0)]
        public void LogicalValuesAndTextShouldFollowTheRulesForReferences(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("MIN(2,TRUE)", 1)]
        [DataRow("MAX(0.5,TRUE)", 1)]
        [DataRow("MEDIAN(2,TRUE)", 1.5)]
        [DataRow("VAR.P(2,TRUE)", 0.25)]
        [DataRow("VAR.S(2,TRUE)", 0.5)]
        [DataRow("STDEV.S(2,TRUE)", 0.7071067811865476)]
        [DataRow("STDEV.P(2,FALSE)", 1)]
        [DataRow("LARGE(TRUE,1)", 1)]
        [DataRow("SMALL(TRUE,1)", 1)]
        [DataRow("AVEDEV(2,TRUE)", 0.5)]
        [DataRow("DEVSQ(2,TRUE)", 0.5)]
        [DataRow("GEOMEAN(4,TRUE)", 2)]
        [DataRow("AVERAGE(2,TRUE)", 1.5)]
        [DataRow("SUMSQ(2,TRUE)", 5)]
        [DataRow("PRODUCT(2,FALSE)", 0)]
        [DataRow("COUNT(2,FALSE)", 2)]
        public void LogicalValuesShouldBeConvertedWhenSuppliedDirectly(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("PRODUCT(2,\"3\")", 6)]
        [DataRow("SUMSQ(1,\"2\")", 5)]
        [DataRow("KURT(3,{4,5},\"2\",3,4,5,6,4,7)", -0.15179963720841627)]
        [DataRow("MAXA(1,\"2\")", 2)]
        [DataRow("MINA(2,\"1\")", 1)]
        [DataRow("COUNT(1,\"test\")", 1)]
        [DataRow("COUNT(\"2020-01-01\")", 1)]
        [DataRow("MEDIAN(1,2,{\"3\"})", 1.5)]
        public void NumericTextShouldBeConvertedWhenSuppliedDirectly(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("MIN(5,)", 0)]
        [DataRow("MAX(,-1)", 0)]
        [DataRow("AVERAGE(1,)", 0.5)]
        [DataRow("AVERAGEA(1,)", 0.5)]
        [DataRow("COUNT(1,)", 2)]
        [DataRow("PRODUCT(5,)", 5)]
        [DataRow("STDEVA(1,)", 0.7071067811865476)]
        [DataRow("VARA(1,)", 0.5)]
        [DataRow("VARPA(1,)", 0.25)]
        [DataRow("SKEW(3,,TRUE,-3)", -0.56)]
        [DataRow("SKEW.P(3,,TRUE,-3)", -0.32331615074619025)]
        [DataRow("AGGREGATE(4,,A1:A4)", 4)]
        [DataRow("AGGREGATE(6,7,D1:D2)", 1)]
        [DataRow("AGGREGATE(12,7,D1:D2)", 1)]
        public void OmittedArgumentsShouldBeZero(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("PRODUCT(B1:B2)", 0)]
        [DataRow("PRODUCT(A2,A3)", 0)]
        [DataRow("MAXA(B1:B2)", 0)]
        [DataRow("MINA(B1:B2)", 0)]
        [DataRow("MINA(A1,C1:C2)", 2)]
        public void ShouldReturnResultWhenThereAreNoValues(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("MIN(5,INDEX(B1:B2,1))", 5)]
        [DataRow("MIN(5,OFFSET(A1,1,0))", 5)]
        [DataRow("MIN(5,INDIRECT(\"B1\"))", 5)]
        [DataRow("MIN(5,IF(TRUE,B1))", 5)]
        [DataRow("MIN(5,CHOOSE(1,B1))", 5)]
        [DataRow("MAX(0,CHOOSE(1,E1))", 0)]
        [DataRow("MEDIAN(2,CHOOSE(1,E1))", 2)]
        [DataRow("SUM(2,CHOOSE(1,E1))", 2)]
        [DataRow("PRODUCT(2,CHOOSE(1,E2))", 2)]
        [DataRow("PRODUCT(2,IFS(TRUE,E2))", 2)]
        [DataRow("SUM(IFS(TRUE,A1:A4))", 6)]
        [DataRow("PRODUCT(2,SWITCH(1,1,E2))", 2)]
        [DataRow("SUM(MAP(E1:E2,LAMBDA(x,PRODUCT(x,2))))", 4)]
        [DataRow("SUM(MAP(E1:E2,LAMBDA(x,MEDIAN(x,2))))", 4)]
        [DataRow("SUM(MAP(E1:E2,LAMBDA(x,SUM(x,2))))", 4)]
        [DataRow("SUM(BYROW(E1:E2,LAMBDA(x,PRODUCT(x,2))))", 4)]
        [DataRow("SUM(BYCOL(E2:F2,LAMBDA(x,PRODUCT(x,2))))", 4)]
        [DataRow("REDUCE(3,E1:E2,LAMBDA(a,b,PRODUCT(a,b)))", 3)]
        [DataRow("REDUCE(3,E1:E2,_xleta.PRODUCT)", 3)]
        [DataRow("REDUCE(3,E2,LAMBDA(a,b,PRODUCT(a,b)))", 3)]
        [DataRow("SUM(SCAN(3,E1:E2,LAMBDA(a,b,PRODUCT(a,b))))", 6)]
        [DataRow("SUM(SCAN(3,E1:E2,_xleta.PRODUCT))", 6)]
        [DataRow("LambdaName(E2)", 2)]
        [DataRow("LAMBDA(x,PRODUCT(x,2))(E2)", 2)]
        [DataRow("MIN(5,XLOOKUP(2,A1:A2,B1:B2))", 5)]
        [DataRow("MIN(5,TextName)", 5)]
        [DataRow("MIN(5,BlankName)", 5)]
        [DataRow("LET(x,B1,MIN(5,x))", 5)]
        [DataRow("MAX(0,LET(x,E1,x))", 0)]
        [DataRow("MEDIAN(2,LET(x,E1,x))", 2)]
        [DataRow("PRODUCT(2,LET(x,E2,x))", 2)]
        [DataRow("SUM(1,LET(x,A5,x))", 1)]
        [DataRow("SUM(1,LET(x,E1,LET(y,x,y)))", 1)]
        [DataRow("SUM(1,LET(x,E1,CHOOSE(1,x)))", 1)]
        [DataRow("MAX(0,LET(x,TRUE,x))", 1)]
        [DataRow("SUM(1,LET(x,E1,x+0))", 2)]
        [DataRow("ROW(LET(x,A2,x))", 2)]
        [DataRow("SUM(LET(x,A1,x):A4)", 6)]
        [DataRow("SUM(OFFSET(LET(x,A1,x),3,0))", 4)]
        public void ReferencesReturnedByFunctionsShouldNotBeHandledAsDirectArguments(string formula, double expected)
        {
            _sheet.Cells["E1"].Value = true;
            _sheet.Cells["E2"].Value = "abc";
            _sheet.Cells["F2"].Value = "abc";
            _package.Workbook.Names.AddFormula("LambdaName", "LAMBDA(x,PRODUCT(x,2))");
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("MODE(1,2,2,TRUE)", 2)]
        [DataRow("MODE(1,1,\"a\")", 1)]
        [DataRow("MODE.SNGL(1,2,2,TRUE)", 2)]
        [DataRow("MODE.MULT(1,1,\"a\")", 1)]
        public void ModeShouldIgnoreLogicalValuesAndText(string formula, double expected)
        {
            AssertNumber(expected, formula);
        }

        [TestMethod]
        [DataRow("PRODUCT(2,IFERROR(E2,1))", eErrorType.Value)]
        [DataRow("MODE(1,1,)", eErrorType.Value)]
        [DataRow("PRODUCT(2,\"a\")", eErrorType.Value)]
        [DataRow("SUMSQ(1,\"test\")", eErrorType.Value)]
        [DataRow("MEDIAN(1,2,\"a\")", eErrorType.Value)]
        [DataRow("HARMEAN(1,4,\"a\")", eErrorType.Value)]
        [DataRow("MAXA(1,\"a\")", eErrorType.Value)]
        [DataRow("MINA(1,\"a\")", eErrorType.Value)]
        [DataRow("STDEVA(\"red\",1,2)", eErrorType.Value)]
        [DataRow("VARA(1,\"test\")", eErrorType.Value)]
        [DataRow("VARPA(1,\"test\")", eErrorType.Value)]
        [DataRow("STDEVPA(1,\"test\")", eErrorType.Value)]
        [DataRow("MODE.MULT(3,,TRUE,\"test\")", eErrorType.Value)]
        [DataRow("MIN(1,\"a\")", eErrorType.Value)]
        [DataRow("AVERAGEA(1,\"a\")", eErrorType.Value)]
        [DataRow("MAXA(D1:D2)", eErrorType.Div0)]
        [DataRow("AVERAGE(A2,A3)", eErrorType.Div0)]
        public void ShouldReturnError(string formula, eErrorType expected)
        {
            _sheet.Cells["E2"].Value = "abc";
            Assert.AreEqual(ExcelErrorValue.Create(expected), Calculate(formula), formula);
        }
    }
}
