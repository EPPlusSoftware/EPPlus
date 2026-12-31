using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System;
using System.IO;

namespace EPPlusTest.FormulaParsing.Excel.Functions.MathFunctions
{
    [TestClass]
    public class DecimalFunctionTests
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
        [DataRow("DECIMAL(\"1F\",16)", 31d)]
        [DataRow("DECIMAL(\"1f\",16)", 31d)]
        [DataRow("DECIMAL(\" 1F\",16)", 31d)]
        [DataRow("DECIMAL(101,2)", 5d)]
        [DataRow("DECIMAL(\"7Z\",36.9)", 287d)]
        [DataRow("DECIMAL(\"\",16)", 0d)]
        [DataRow("DECIMAL(REPT(\"F\",12),16)", 281474976710655d)]
        [DataRow("DECIMAL(A1,16)", 31d)]
        [DataRow("DECIMAL(A2,A3)", 5d)]
        [DataRow("DECIMAL(B1,16)", 0d)]
        [DataRow("SUM(DECIMAL({\"A\",\"B\"},16))", 21d)]
        [DataRow("SUM(DECIMAL(\"11\",{2,10}))", 14d)]
        public void ShouldConvertToDecimal(string formula, double expected)
        {
            var result = Calculate(formula);
            Assert.IsInstanceOfType<double>(result, formula);
            Assert.AreEqual(expected, (double)result, System.Math.Abs(expected) * 1E-9, formula);
        }

        [TestMethod]
        [DataRow("DECIMAL(\"0x1F\",16)", 31d)]
        [DataRow("DECIMAL(\"x1F\",16)", 31d)]
        [DataRow("DECIMAL(\"1Fh\",16)", 31d)]
        [DataRow("DECIMAL(\"101b\",2)", 5d)]
        [DataRow("DECIMAL(\"x\",16)", 0d)]
        [DataRow("DECIMAL(\"7h\",18)", 143d)]
        [DataRow("DECIMAL(\"x1\",36)", 1189d)]
        public void ShouldIgnoreBasePrefixAndSuffix(string formula, double expected)
        {
            var result = Calculate(formula);
            Assert.IsInstanceOfType<double>(result, formula);
            Assert.AreEqual(expected, (double)result, System.Math.Abs(expected) * 1E-9, formula);
        }

        [TestMethod]
        [DataRow("DECIMAL(\"12\",2)", eErrorType.Num)]
        [DataRow("DECIMAL(\"1F \",16)", eErrorType.Num)]
        [DataRow("DECIMAL(\"-1\",10)", eErrorType.Num)]
        [DataRow("DECIMAL(\"1.5\",10)", eErrorType.Num)]
        [DataRow("DECIMAL(\"h\",16)", eErrorType.Num)]
        [DataRow("DECIMAL(\"0b11\",2)", eErrorType.Num)]
        [DataRow("DECIMAL(\"11\",1.99)", eErrorType.Num)]
        [DataRow("DECIMAL(\"11\",37)", eErrorType.Num)]
        [DataRow("DECIMAL(\"11\",\"x\")", eErrorType.Value)]
        [DataRow("DECIMAL(REPT(\"1\",256),2)", eErrorType.Value)]
        [DataRow("DECIMAL(1/0,16)", eErrorType.Div0)]
        public void ShouldReturnErrorForInvalidArguments(string formula, eErrorType expected)
        {
            Assert.AreEqual(ExcelErrorValue.Create(expected), Calculate(formula), formula);
        }
    }
}
