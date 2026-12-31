using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System;
using System.IO;

namespace EPPlusTest.FormulaParsing.Excel.Functions.Statistical
{
    [TestClass]
    public class StatisticalCompatibilityFunctionsTests
    {
        private static object Calculate(string formula)
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Sheet1");
                sheet.Cells["A1"].Value = "1F";
                sheet.Cells["A2"].Value = 101;
                sheet.Cells["A3"].Value = 2;
                sheet.Cells["H1"].Formula = formula;
                sheet.Calculate();
                return sheet.Cells["H1"].Value;
            }
        }

        [TestMethod]
        [DataRow("F.DIST.RT(2,3,8)", 0.19265742650299d)]
        [DataRow("F.DIST.RT(2,3.9,8.9)", 0.19265742650299d)]
        [DataRow("F.DIST.RT(0,3,8)", 1d)]
        [DataRow("TINV(0.05,8)", 2.30600413520417d)]
        [DataRow("TINV(0.05,8.9)", 2.30600413520417d)]
        [DataRow("FINV(0.05,3,8)", 4.06618055135116d)]
        [DataRow("FINV(1,3,8)", 0d)]
        [DataRow("LOGNORMDIST(3,1,0.5)", 0.578174100802873d)]
        [DataRow("CRITBINOM(20,0.3,0.9)", 9d)]
        [DataRow("CRITBINOM(20.9,0.3,0.05)", 3d)]
        [DataRow("SUM(LOGNORMDIST({1,2,3},1,0.5))", 0.870629163485962d)]
        [DataRow("SUM(F.DIST.RT({1,2},3,8))", 0.633756506244163d)]
        [DataRow("SUM(TINV({0.05,0.1},8))", 4.16555217273507d)]
        [DataRow("SUM(FINV(0.05,{3,4},8))", 7.90403390590706d)]
        [DataRow("SUM(CRITBINOM(20,0.3,{0.5,0.9}))", 15d)]
        public void ShouldCalculate(string formula, double expected)
        {
            var result = Calculate(formula);
            Assert.IsInstanceOfType<double>(result, formula);
            Assert.AreEqual(expected, (double)result, System.Math.Abs(expected) * 1E-9, formula);
        }

        [TestMethod]
        [DataRow("F.DIST.RT(20,200,1000)", 1.62412207283766E-244d)]
        [DataRow("FDIST(100,100,30)", 1.90711614066823E-24d)]
        [DataRow("FINV(0.000000000000000001,3,8)", 105616.510992996d)]
        [DataRow("F.INV.RT(0.000000000000000001,3,8)", 105616.510992996d)]
        [DataRow("CRITBINOM(1000,0.5,0.9)", 520d)]
        [DataRow("BINOM.INV(5000,0.5,0.9)", 2545d)]
        [DataRow("BINOM.DIST(510,1000,0.5,TRUE)", 0.746669978687773d)]
        [DataRow("FINV(0.999999,100,3)", 0.0840683258720842d)]
        [DataRow("BINOM.INV(100000,0.5,0.9)", 50203d)]
        [DataRow("BINOM.DIST(100,171,0.5,TRUE)", 0.989246728768375d)]
        [DataRow("BINOM.DIST(159,160,0.9995,TRUE)", 0.0769021219119563d)]
        [DataRow("BINOM.DIST(169,170,0.999,TRUE)", 0.156406939704864d)]
        [DataRow("BINOM.DIST(10,1000,0.5,TRUE)", 2.48333879148972E-278d)]
        [DataRow("BINOM.INV(160,0.9995,0.0001)", 158d)]
        [DataRow("CRITBINOM(1000,0.5,0.999999999999)", 611d)]
        [DataRow("CRITBINOM(170,0.3,0.999999999999999)", 101d)]
        [DataRow("BINOM.INV(2147483646,0.000000001,0.5)", 2d)]
        [DataRow("F.INV.RT(0.00000000000001,2,500)", 34.4068214558577d)]
        [DataRow("F.INV.RT(0.000000000000000001,2,200)", 51.3561248436208d)]
        [DataRow("F.INV.RT(0.000000000001,2,10000)", 27.7075092802159d)]
        [DataRow("BINOM.DIST(510,1000,0.5,FALSE)", 0.020656351649512d)]
        public void ShouldCalculateExtremeValues(string formula, double expected)
        {
            var result = Calculate(formula);
            Assert.IsInstanceOfType<double>(result, formula);
            Assert.AreEqual(expected, (double)result, System.Math.Abs(expected) * 1E-9, formula);
        }

        [TestMethod]
        [DataRow("F.DIST.RT(-1,3,8)", eErrorType.Num)]
        [DataRow("F.DIST.RT(2,0.9,8)", eErrorType.Num)]
        [DataRow("F.DIST.RT(1,3,10000000001)", eErrorType.Num)]
        [DataRow("TINV(0,8)", eErrorType.Num)]
        [DataRow("TINV(2,8)", eErrorType.Num)]
        [DataRow("TINV(0.05,0.5)", eErrorType.Num)]
        [DataRow("FINV(0,3,8)", eErrorType.Num)]
        [DataRow("FINV(1.1,3,8)", eErrorType.Num)]
        [DataRow("LOGNORMDIST(0,1,0.5)", eErrorType.Num)]
        [DataRow("LOGNORMDIST(3,1,0)", eErrorType.Num)]
        [DataRow("CRITBINOM(-1,0.3,0.9)", eErrorType.Num)]
        [DataRow("BINOM.INV(2147483647,0.000000001,0.5)", eErrorType.Num)]
        [DataRow("CRITBINOM(2147483647,0.000000001,0.5)", eErrorType.Num)]
        [DataRow("BINOM.DIST(3,2147483647,0.000000001,TRUE)", eErrorType.Num)]
        [DataRow("CRITBINOM(20,0.3,1)", eErrorType.Num)]
        public void ShouldReturnErrorForInvalidArguments(string formula, eErrorType expected)
        {
            Assert.AreEqual(ExcelErrorValue.Create(expected), Calculate(formula), formula);
        }

        [TestMethod]
        [DataRow("HYPGEOM.DIST(2,5,12,40,TRUE)", "_xlfn.HYPGEOM.DIST(")]
        [DataRow("F.DIST.RT(2,3,8)", "_xlfn.F.DIST.RT(")]
        [DataRow("DECIMAL(101,2)", "_xlfn.DECIMAL(")]
        [DataRow("HYPGEOMDIST(2,5,12,40)", "<f>HYPGEOMDIST(")]
        [DataRow("TINV(0.05,8)", "<f>TINV(")]
        [DataRow("FINV(0.05,3,8)", "<f>FINV(")]
        [DataRow("LOGNORMDIST(3,1,0.5)", "<f>LOGNORMDIST(")]
        [DataRow("CRITBINOM(20,0.3,0.9)", "<f>CRITBINOM(")]
        public void ShouldSaveWithCorrectPrefix(string formula, string expected)
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Sheet1");
                sheet.Cells["A1"].Formula = formula;
                sheet.Calculate();
                using (var stream = new MemoryStream())
                {
                    package.SaveAs(stream);
                    stream.Position = 0;
                    using (var saved = new ExcelPackage(stream))
                    {
                        var part = saved.ZipPackage.GetPart(new Uri("/xl/worksheets/sheet1.xml", UriKind.Relative));
                        using (var reader = new StreamReader(part.GetStream()))
                        {
                            StringAssert.Contains(reader.ReadToEnd(), expected);
                        }
                    }
                }
            }
        }
    }
}
