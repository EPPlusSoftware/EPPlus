using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.Functions.Statistical
{
    [TestClass]
    public class DistributionLargeValueTests
    {
        private static object Calculate(string formula)
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Sheet1");
                sheet.Cells["A1"].Formula = formula;
                sheet.Calculate();
                return sheet.Cells["A1"].Value;
            }
        }

        private static void AssertResult(string formula, double expected)
        {
            var result = Calculate(formula);
            Assert.IsInstanceOfType(result, typeof(double), $"{formula} returned {result}");
            Assert.AreEqual(expected, (double)result, System.Math.Max(System.Math.Abs(expected) * 1E-8, 1E-300), formula);
        }

        [DataTestMethod]
        [DataRow("POISSON.DIST(1000000,5,TRUE)", 1d)]
        [DataRow("POISSON.DIST(1000000,5,FALSE)", 0d)]
        [DataRow("POISSON.DIST(171,171,TRUE)", 0.520323395966484)]
        [DataRow("POISSON.DIST(171,171,FALSE)", 0.030493014928503)]
        [DataRow("POISSON.DIST(800,700,TRUE)", 0.999899933688376)]
        [DataRow("POISSON.DIST(800,700,FALSE)", 1.53182954435491E-05)]
        [DataRow("POISSON.DIST(100000,100000,TRUE)", 0.50084104309934)]
        [DataRow("POISSON.DIST(100000,100000,FALSE)", 0.0012615652097053)]
        [DataRow("POISSON.DIST(99000,100000,TRUE)", 0.000774200829444738)]
        [DataRow("POISSON.DIST(99000,100000,FALSE)", 8.40127193393756E-06)]
        [DataRow("POISSON.DIST(1000000,1000000,TRUE)", 0.500265961486284)]
        [DataRow("POISSON.DIST(1000000,1000000,FALSE)", 0.000398942247156244)]
        [DataRow("POISSON.DIST(10000000000,10000000000,TRUE)", 0.500002659615203)]
        [DataRow("POISSON.DIST(10000000000,10000000000,FALSE)", 3.98942280398108E-06)]
        [DataRow("POISSON.DIST(1000000000000,1000000000000,TRUE)", 0.50000026596152)]
        [DataRow("POISSON.DIST(1000000000000,1000000000000,FALSE)", 3.98942280401399E-07)]
        [DataRow("POISSON.DIST(999997000000,1000000000000,TRUE)", 0.00134989433842198)]
        [DataRow("POISSON.DIST(999997000000,1000000000000,FALSE)", 4.43183511671134E-09)]
        public void Poisson(string formula, double expected)
        {
            AssertResult(formula, expected);
            AssertResult(formula.Replace("POISSON.DIST", "POISSON"), expected);
        }

        [DataTestMethod]
        [DataRow("SUM(POISSON.DIST({1;2;3},2,TRUE))", 1.93980572639145)]
        [DataRow("SUM(POISSON({1;2;3},2,TRUE))", 1.93980572639145)]
        [DataRow("SUM(POISSON.DIST(2,{1,2,3},FALSE))", 0.678652094714334)]
        [DataRow("SUM(POISSON.DIST(2,3,{TRUE,FALSE}))", 0.647231888782231)]
        [DataRow("SUM(NEGBINOMDIST({1;2;3},5,0.5))", 0.33203125)]
        public void Arrays(string formula, double expected)
        {
            AssertResult(formula, expected);
        }

        [DataTestMethod]
        [DataRow("NEGBINOM.DIST(10,5,0.25,TRUE)", 0.313514058478177)]
        [DataRow("NEGBINOM.DIST(10,5,0.25,FALSE)", 0.0550486603751779)]
        [DataRow("NEGBINOM.DIST(500,500,0.5,TRUE)", 0.51261250908918)]
        [DataRow("NEGBINOM.DIST(500,500,0.5,FALSE)", 0.0126125090891804)]
        [DataRow("NEGBINOM.DIST(100000,100000,0.5,TRUE)", 0.500892060942999)]
        [DataRow("NEGBINOM.DIST(100000,100000,0.5,FALSE)", 0.00089206094299951)]
        [DataRow("NEGBINOM.DIST(50000,100,0.002,TRUE)", 0.521310292266906)]
        [DataRow("NEGBINOM.DIST(50000,100,0.002,FALSE)", 7.96264532096119E-05)]
        [DataRow("NEGBINOM.DIST(2147483640,8,0.5,TRUE)", 1d)]
        [DataRow("NEGBINOM.DIST(2147483640,8,0.5,FALSE)", 0d)]
        [DataRow("NEGBINOM.DIST(3,2147483646,0.999,TRUE)", 0d)]
        [DataRow("NEGBINOM.DIST(3,2147483646,0.999,FALSE)", 0d)]
        [DataRow("NEGBINOM.DIST(10000000000,10000000000,0.5,TRUE)", 0.500002820947918)]
        [DataRow("NEGBINOM.DIST(1E+15,1E+15,0.5,TRUE)", 0.500000008920621)]
        public void NegativeBinomial(string formula, double expected)
        {
            AssertResult(formula, expected);
        }

        [DataTestMethod]
        [DataRow("NEGBINOM.DIST(5,1,0,TRUE)")]
        [DataRow("NEGBINOM.DIST(5,1,0,FALSE)")]
        [DataRow("NEGBINOM.DIST(0,1,1,TRUE)")]
        [DataRow("NEGBINOM.DIST(0,1,1,FALSE)")]
        [DataRow("NEGBINOMDIST(5,1,0)")]
        [DataRow("NEGBINOMDIST(0,1,1)")]
        public void NegativeBinomialProbabilityZeroOrOne(string formula)
        {
            Assert.AreEqual(ExcelErrorValue.Create(eErrorType.Num), Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("NEGBINOMDIST(10,5,0.25)", 0.0550486603751779)]
        [DataRow("NEGBINOMDIST(500,500,0.5)", 0.0126125090891804)]
        public void NegativeBinomialCompatibility(string formula, double expected)
        {
            AssertResult(formula, expected);
        }

        [DataTestMethod]
        [DataRow("BINOM.DIST.RANGE(1000,0.5,400,500)", 0.512612508999096)]
        [DataRow("BINOM.DIST.RANGE(60,0.75,48,48)", 0.0839749674290475)]
        [DataRow("BINOM.DIST.RANGE(60,0.75,45,50)", 0.523629793471887)]
        [DataRow("BINOM.DIST.RANGE(100000,0.5,49900,50100)", 0.474974235682869)]
        [DataRow("BINOM.DIST.RANGE(100000,0.3,0,29900)", 0.246239343788137)]
        [DataRow("BINOM.DIST.RANGE(2147483646,0.000000001,0,3)", 0.829578253639351)]
        [DataRow("BINOM.DIST.RANGE(10,0,0,3)", 1d)]
        [DataRow("BINOM.DIST.RANGE(10,1,0,3)", 0d)]
        [DataRow("BINOM.DIST.RANGE(10,1,3,10)", 1d)]
        [DataRow("BINOM.DIST.RANGE(170,0.999,0,160)", 3.66777134327155E-15)]
        [DataRow("BINOM.DIST.RANGE(171,0.5,0,171)", 1d)]
        [DataRow("BINOM.DIST.RANGE(1000000,0.5,500500,1000000)", 0.158897345681653)]
        [DataRow("BINOM.DIST.RANGE(1000,0.5,500)", 0.0252250181783608)]
        public void BinomialRange(string formula, double expected)
        {
            AssertResult(formula, expected);
        }
    }
}
