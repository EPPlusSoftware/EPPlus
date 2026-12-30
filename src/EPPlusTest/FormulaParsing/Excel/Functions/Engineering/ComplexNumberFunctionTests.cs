using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System.Globalization;
using System.Threading;

namespace EPPlusTest.FormulaParsing.Excel.Functions.Engineering
{
    [TestClass]
    public class ComplexNumberFunctionTests : TestBase
    {
        private static object Calculate(string formula)
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Sheet1");
                sheet.Cells["B1"].Value = "1+i";
                sheet.Cells["B3"].Value = 2;
                sheet.Cells["B4"].Value = true;
                sheet.Cells["A1"].Formula = formula;
                sheet.Calculate();
                return sheet.Cells["A1"].Value;
            }
        }

        [DataTestMethod]
        [DataRow("COMPLEX(5,0)", "5")]
        [DataRow("COMPLEX(0,5)", "5i")]
        [DataRow("COMPLEX(0,0)", "0")]
        [DataRow("COMPLEX(1,-1)", "1-i")]
        [DataRow("COMPLEX(0,1,\"j\")", "j")]
        [DataRow("COMPLEX(1,2,B2)", "1+2i")]
        [DataRow("COMPLEX(1/3/1E+4,1)", "0.0000333333333333333+i")]
        [DataRow("COMPLEX(1/3/1E+6,1)", "3.33333333333333E-07+i")]
        [DataRow("COMPLEX(1.5E+21,-2E-7)", "1.5E+21-0.0000002i")]
        [DataRow("IMSQRT(\"-3+4i\")", "1+2i")]
        [DataRow("IMSQRT(\"3-4i\")", "2-i")]
        [DataRow("IMSQRT(\"0\")", "0")]
        [DataRow("IMLN(\"-5\")", "1.6094379124341+3.14159265358979i")]
        [DataRow("IMLOG2(\"-5\")", "2.32192809488736+4.53236014182719i")]
        [DataRow("IMLOG10(\"-5\")", "0.698970004336019+1.36437635384184i")]
        [DataRow("IMPOWER(\"-3+4i\",-1)", "-0.12-0.16i")]
        [DataRow("IMCOS(\"3+4i\")", "-27.0349456030742-3.85115333481178i")]
        [DataRow("IMEXP(\"-12\")", "6.14421235332821E-06")]
        [DataRow("IMEXP(\"3+4i\")", "-13.1287830814622-15.200784463068i")]
        [DataRow("IMSEC(\"1+800i\")", "0")]
        [DataRow("IMCSCH(\"800\")", "0")]
        [DataRow("IMCSCH(\"3+4i\")", "-0.0648774713706355+0.0754898329158637i")]
        [DataRow("IMSEC(\"4+3i\")", "-0.0652940278579471-0.0752249603027732i")]
        [DataRow("IMTAN(\"1+800i\")", "i")]
        [DataRow("IMCOT(\"1+800i\")", "-i")]
        [DataRow("IMSUM(0.1,0.2)", "0.3")]
        [DataRow("IMSUM(B1:B3)", "3+i")]
        [DataRow("IMPRODUCT(\"2\",B1,B3)", "4+4i")]
        [DataRow("IMPRODUCT(\"0\",\"1+i\")", "0")]
        [DataRow("IMPRODUCT(B1:B3)", "0")]
        [DataRow("IMPRODUCT(B1,,B3)", "2+2i")]
        [DataRow("IMPRODUCT(\"2\",,\"3\")", "6")]
        [DataRow("IMPRODUCT(B1,)", "1+i")]
        [DataRow("IMPRODUCT(B1,B2)", "0")]
        public void ShouldReturnComplexNumberAsText(string formula, string expected)
        {
            SwitchToCulture();
            try
            {
                Assert.AreEqual(expected, Calculate(formula));
            }
            finally
            {
                SwitchBackToCurrentCulture();
            }
        }

        [DataTestMethod]
        [DataRow("IMAGINARY(\"3-4i\")", -4d)]
        [DataRow("IMAGINARY(\"5\")", 0d)]
        [DataRow("IMAGINARY(\"1 + 2i\")", 2d)]
        [DataRow("IMAGINARY(\"1.2E+15-3E+14i\")", -3E14)]
        [DataRow("IMREAL(\"1E-20-3i\")", 1E-20)]
        [DataRow("IMABS(\"1-j\")", 1.4142135623731)]
        [DataRow("IMARGUMENT(\"-3+4i\")", 2.21429743558818)]
        [DataRow("IMARGUMENT(\"-5\")", 3.14159265358979)]
        public void ShouldReturnNumber(string formula, double expected)
        {
            SwitchToCulture();
            try
            {
                var result = Calculate(formula);
                Assert.IsInstanceOfType(result, typeof(double));
                Assert.AreEqual(expected, (double)result, 1E-13);
            }
            finally
            {
                SwitchBackToCurrentCulture();
            }
        }

        [DataTestMethod]
        [DataRow("COMPLEX(TRUE,2)", eErrorType.Value)]
        [DataRow("IMREAL(TRUE)", eErrorType.Value)]
        [DataRow("IMSUM(B3:B4)", eErrorType.Value)]
        [DataRow("IMPOWER(B1,B4)", eErrorType.Value)]
        [DataRow("IMREAL(\"\")", eErrorType.Num)]
        [DataRow("IMREAL(\"1 2i\")", eErrorType.Num)]
        [DataRow("IMSUB(\"i\",\"j\")", eErrorType.Num)]
        [DataRow("IMDIV(\"1+i\",\"0\")", eErrorType.Num)]
        [DataRow("IMPOWER(\"0\",0)", eErrorType.Num)]
        [DataRow("IMCSC(\"0\")", eErrorType.Num)]
        [DataRow("IMSINH(\"800\")", eErrorType.Num)]
        [DataRow("IMARGUMENT(\"0\")", eErrorType.Div0)]
        public void ShouldReturnError(string formula, eErrorType expected)
        {
            Assert.AreEqual(ExcelErrorValue.Create(expected), Calculate(formula));
        }

        [TestMethod]
        public void ShouldUseDecimalSeparatorOfCurrentCulture()
        {
            var culture = Thread.CurrentThread.CurrentCulture;
            Thread.CurrentThread.CurrentCulture = new CultureInfo("sv-SE");
            try
            {
                Assert.AreEqual("-1,5-2,5i", Calculate("COMPLEX(-1.5,-2.5)"));
                Assert.AreEqual(-2.5, Calculate("IMAGINARY(COMPLEX(-1.5,-2.5))"));
                Assert.AreEqual("0,00001-i", Calculate("COMPLEX(0.00001,-1)"));
            }
            finally
            {
                Thread.CurrentThread.CurrentCulture = culture;
            }
        }
    }
}
