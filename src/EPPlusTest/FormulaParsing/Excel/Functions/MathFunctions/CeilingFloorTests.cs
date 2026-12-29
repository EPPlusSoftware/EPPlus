using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.Excel.Functions.MathFunctions
{
    [TestClass]
    public class CeilingFloorTests : TestBase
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

        [DataTestMethod]
        [DataRow("CEILING(4.43,0.3)", 4.5)]
        [DataRow("CEILING(4.43,0.6)", 4.8)]
        [DataRow("CEILING(10.123456,0.23)", 10.35)]
        [DataRow("CEILING(1.5,0.1)", 1.5)]
        [DataRow("FLOOR(4.3,0.1)", 4.3)]
        [DataRow("CEILING.MATH(4.43,0.3)", 4.5)]
        [DataRow("FLOOR.MATH(7.1,0.1)", 7.1)]
        [DataRow("CEILING.PRECISE(4.43,0.6)", 4.8)]
        [DataRow("FLOOR.PRECISE(7.1,0.1)", 7.1)]
        [DataRow("ISO.CEILING(4.43,0.3)", 4.5)]
        [DataRow("CEILING(1.1E-20,1E-21)", 1.1E-20)]
        public void DecimalSignificance(string formula, double expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("CEILING(-2.5,2)", -2d)]
        [DataRow("CEILING(-2.5,-2)", -4d)]
        [DataRow("FLOOR(-2.5,2)", -4d)]
        [DataRow("FLOOR(-8.1,2)", -10d)]
        [DataRow("FLOOR(-2.5,-2)", -2d)]
        [DataRow("CEILING.MATH(-5.5,2)", -4d)]
        [DataRow("CEILING.MATH(-5.5,2,-1)", -6d)]
        [DataRow("FLOOR.MATH(-5.5,2)", -6d)]
        [DataRow("FLOOR.MATH(-5.5,2,-1)", -4d)]
        [DataRow("CEILING.PRECISE(-4.3,-2)", -4d)]
        [DataRow("FLOOR.PRECISE(4.3,-2)", 4d)]
        [DataRow("ISO.CEILING(4.3,-2)", 6d)]
        [DataRow("ISO.CEILING(-4.3,-2)", -4d)]
        public void NegativeNumberOrSignificance(string formula, double expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("CEILING(5,0)", 0d)]
        [DataRow("FLOOR(0,0)", 0d)]
        [DataRow("CEILING.MATH(3.14,0)", 0d)]
        [DataRow("FLOOR.MATH(3.14,0)", 0d)]
        [DataRow("FLOOR.MATH(3.14,B1)", 0d)]
        [DataRow("CEILING.PRECISE(3.14,B1)", 0d)]
        [DataRow("CEILING.MATH(3.14,)", 4d)]
        [DataRow("FLOOR.PRECISE(3.14,)", 3d)]
        public void SignificanceIsZeroBlankOrOmitted(string formula, double expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("FLOOR(TIME(17,30,0),TIME(0,15,0))=TIME(17,30,0)", true)]
        [DataRow("FLOOR(TIME(23,30,0),TIME(0,15,0))=TIME(23,30,0)", true)]
        [DataRow("FLOOR(TIME(17,40,0),TIME(0,15,0))=TIME(17,30,0)", true)]
        [DataRow("HOUR(CEILING(TIME(17,0,0),1/96))", 17)]
        [DataRow("MINUTE(CEILING(TIME(17,0,0),1/96))", 0)]
        [DataRow("HOUR(FLOOR(TIME(19,0,0),1/96))", 19)]
        [DataRow("MINUTE(FLOOR(TIME(19,0,0),1/96))", 0)]
        [DataRow("INT(FLOOR(133/3+0.1,1/3)*3)", 133)]
        [DataRow("INT(FLOOR(199/3+0.1,1/3)*3)", 199)]
        [DataRow("FLOOR.MATH(7.1,0.1)=7.1", true)]
        [DataRow("SUMPRODUCT(--(FLOOR.MATH(ROW(1:300)/10,0.1)=ROW(1:300)/10))", 300d)]
        public void ResultCanBeComparedAndCalculated(string formula, object expected)
        {
            Assert.AreEqual(expected, Calculate(formula));
        }

        [DataTestMethod]
        [DataRow("FLOOR")]
        [DataRow("CEILING")]
        [DataRow("FLOOR.MATH")]
        [DataRow("CEILING.MATH")]
        [DataRow("ISO.CEILING")]
        public void EveryQuarterOfADayIsUnchanged(string function)
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Sheet1");
                for (var i = 0; i < 96; i++)
                {
                    var time = $"TIME({i / 4},{i % 4 * 15},0)";
                    sheet.Cells[i + 1, 1].Formula = $"{function}({time},TIME(0,15,0))";
                    sheet.Cells[i + 1, 2].Formula = $"{function}({time},1/96)";
                }
                sheet.Calculate();
                for (var i = 0; i < 96; i++)
                {
                    Assert.AreEqual(i / 96d, sheet.Cells[i + 1, 1].GetValue<double>(), 1E-12, sheet.Cells[i + 1, 1].Formula);
                    Assert.AreEqual(i / 96d, sheet.Cells[i + 1, 2].GetValue<double>(), 1E-12, sheet.Cells[i + 1, 2].Formula);
                }
            }
        }

        [DataTestMethod]
        [DataRow("CEILING(2.5,-2)", eErrorType.Num)]
        [DataRow("FLOOR(2.5,-2)", eErrorType.Num)]
        [DataRow("FLOOR(5,0)", eErrorType.Div0)]
        [DataRow("FLOOR(5,B1)", eErrorType.Div0)]
        public void ReturnsError(string formula, eErrorType expected)
        {
            Assert.AreEqual(ExcelErrorValue.Create(expected), Calculate(formula));
        }
    }
}
