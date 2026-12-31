using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System;
using System.IO;

namespace EPPlusTest.FormulaParsing.Excel.Functions.Statistical
{
    [TestClass]
    public class HypgeomDistTests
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
        [DataRow("HYPGEOM.DIST(2,5,12,40,FALSE)", 0.328591749644381d)]
        [DataRow("HYPGEOM.DIST(2,5,12,40,)", 0.328591749644381d)]
        [DataRow("HYPGEOM.DIST(2,5,12,40,Z1)", 0.328591749644381d)]
        [DataRow("HYPGEOM.DIST(2,5,12,40,TRUE)", 0.851351351351352d)]
        [DataRow("HYPGEOM.DIST(2.9,5.9,12.9,40.9,TRUE)", 0.851351351351352d)]
        [DataRow("HYPGEOMDIST(2,5,12,40)", 0.328591749644381d)]
        [DataRow("HYPGEOM.DIST(6,5,12,40,FALSE)", 0d)]
        [DataRow("HYPGEOM.DIST(6,5,12,40,TRUE)", 1d)]
        [DataRow("HYPGEOM.DIST(0,30,12,40,TRUE)", 0d)]
        [DataRow("HYPGEOM.DIST(0,0,0,0,TRUE)", 1d)]
        [DataRow("SUM(HYPGEOM.DIST({0,1,2},5,12,40,FALSE))", 0.851351351351351d)]
        public void ShouldCalculate(string formula, double expected)
        {
            var result = Calculate(formula);
            Assert.IsInstanceOfType<double>(result, formula);
            Assert.AreEqual(expected, (double)result, System.Math.Abs(expected) * 1E-9, formula);
        }

        [TestMethod]
        [DataRow("HYPGEOM.DIST(39,140,389,1868,FALSE)", 0.00942416141523715d)]
        [DataRow("HYPGEOM.DIST(39,140,389,1868,TRUE)", 0.98531959853303d)]
        [DataRow("HYPGEOM.DIST(10,1000,5000,100000,TRUE)", 2.35940861479582E-12d)]
        [DataRow("HYPGEOM.DIST(100,1000,5000,100000,FALSE)", 3.48231793628615E-11d)]
        public void ShouldHandleLargePopulations(string formula, double expected)
        {
            var result = Calculate(formula);
            Assert.IsInstanceOfType<double>(result, formula);
            Assert.AreEqual(expected, (double)result, System.Math.Abs(expected) * 1E-9, formula);
        }

        [TestMethod]
        [DataRow("HYPGEOM.DIST(-1,5,12,40,TRUE)", eErrorType.Num)]
        [DataRow("HYPGEOM.DIST(-0.5,5,12,40,TRUE)", eErrorType.Num)]
        [DataRow("HYPGEOM.DIST(2,-1,12,40,TRUE)", eErrorType.Num)]
        [DataRow("HYPGEOM.DIST(2,41,12,40,TRUE)", eErrorType.Num)]
        [DataRow("HYPGEOM.DIST(2,5,41,40,TRUE)", eErrorType.Num)]
        [DataRow("HYPGEOM.DIST(0,0,0,-1,TRUE)", eErrorType.Num)]
        [DataRow("HYPGEOM.DIST(5,100,1000,2147483647,TRUE)", eErrorType.Num)]
        [DataRow("HYPGEOMDIST(5,100,1000,2147483647)", eErrorType.Num)]
        [DataRow("HYPGEOM.DIST(2,5,12,40,\"x\")", eErrorType.Value)]
        [DataRow("HYPGEOMDIST(2,5,\"x\",40)", eErrorType.Value)]
        public void ShouldReturnErrorForInvalidArguments(string formula, eErrorType expected)
        {
            Assert.AreEqual(ExcelErrorValue.Create(expected), Calculate(formula), formula);
        }
    }
}
