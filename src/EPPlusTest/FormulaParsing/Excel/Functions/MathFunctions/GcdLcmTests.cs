using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System;

namespace EPPlusTest.FormulaParsing.Excel.Functions.MathFunctions
{
    [TestClass]
    public class GcdLcmTests : TestBase
    {
        private static object Calculate(string formula)
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Sheet1");
                sheet.Cells["A1"].Value = 12;
                sheet.Cells["A2"].Value = -8;
                sheet.Cells["A3"].Value = 18;
                sheet.Cells["C1"].Formula = formula;
                sheet.Calculate();
                return sheet.Cells["C1"].Value;
            }
        }

        [DataTestMethod]
        [Timeout(30000)]
        [DataRow("GCD(24,36)", 12)]
        [DataRow("GCD(0,5)", 5)]
        [DataRow("GCD(0,0)", 0)]
        [DataRow("GCD(1.2,3.6)", 1)]
        [DataRow("GCD(128,80,44,2^53)", 4)]
        [DataRow("GCD(A1,A3)", 6)]
        [DataRow("LCM(7,2)", 14)]
        [DataRow("LCM(5,0)", 0)]
        [DataRow("LCM(0,0)", 0)]
        [DataRow("LCM(30,105,70,0,0,0)", 0)]
        [DataRow("LCM(50000,60000)", 300000)]
        [DataRow("LCM(1000000,3222)", 1611000000)]
        [DataRow("LCM(100,101,102,103,104)", 1379437800)]
        public void ReturnsAnIntWhenTheResultFits(string formula, int expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [Timeout(30000)]
        [DataRow("GCD(6000000000,4000000000)", 2000000000d)]
        [DataRow("GCD(9000000000,6000000000)", 3000000000d)]
        [DataRow("LCM(1000000,1000001)", 1000001000000d)]
        [DataRow("LCM(2^52,2)", 4503599627370496d)]
        [DataRow("GCD(2^53)", 9007199254740992d)]
        [DataRow("GCD(2^53,0)", 9007199254740992d)]
        [DataRow("LCM(2^53,2)", 9007199254740992d)]
        [DataRow("LCM(2^52,2^53)", 9007199254740992d)]
        [DataRow("LCM(2^53,3,0)", 0d)]
        public void CalculatesWithNumbersLargerThanInt(string formula, double expected)
        {
            Assert.AreEqual(expected, Convert.ToDouble(Calculate(formula)));
        }

        [DataTestMethod]
        [Timeout(30000)]
        [DataRow("GCD(12,-8)")]
        [DataRow("GCD(-8,8)")]
        [DataRow("GCD(-1,5)")]
        [DataRow("GCD(A1:A2)")]
        [DataRow("GCD(-0.5,12)")]
        [DataRow("GCD(12,-1E-10)")]
        [DataRow("LCM(-0.5,12)")]
        [DataRow("LCM(0,-0.5)")]
        [DataRow("GCD(2^53+2,2)")]
        [DataRow("LCM(2^53+2,0)")]
        [DataRow("LCM(2^53,3)")]
        [DataRow("LCM(2^52,3,2)")]
        [DataRow("GCD(1000000000000000000)")]
        [DataRow("LCM(-8,8)")]
        [DataRow("LCM(1000000000000000000,2)")]
        [DataRow("LCM(128,80,44,2^53)")]
        [DataRow("LCM(2^52,3)")]
        [DataRow("LCM(9007199254740991,9007199254740989)")]
        public void ReturnsNumError(string formula)
        {
            Assert.AreEqual(ExcelErrorValue.Create(eErrorType.Num), Calculate(formula));
        }
    }
}
