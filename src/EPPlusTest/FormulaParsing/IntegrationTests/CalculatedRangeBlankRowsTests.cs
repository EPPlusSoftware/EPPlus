using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.FormulaParsing.IntegrationTests
{
    [TestClass]
    public class CalculatedRangeBlankRowsTests
    {
        private static ExcelPackage CreatePackage()
        {
            var package = new ExcelPackage();
            var sheet = package.Workbook.Worksheets.Add("Sheet1");
            for (var row = 1; row <= 3; row++)
            {
                sheet.Cells[row, 1].Value = row;
                sheet.Cells[row, 2].Value = row * 10;
            }
            sheet.Cells["F1"].Value = "abc";
            sheet.Cells["F2"].Value = "bcd";
            sheet.Cells["F3"].Value = "cab";
            sheet.Cells["P1"].Value = 0.2;
            sheet.Cells["P2"].Value = 0.3;
            sheet.Cells["P3"].Value = 0.5;
            sheet.Cells["V1"].Value = "I";
            sheet.Cells["V2"].Value = "V";
            sheet.Cells["V3"].Value = "X";
            return package;
        }

        [DataTestMethod]
        [DataRow("SUMPRODUCT((A1:A10<2)*1)", 8d)]
        [DataRow("SUMPRODUCT((A1:A10=0)*(B1:B10=0))", 7d)]
        [DataRow("SUMPRODUCT(--ISBLANK(A1:A10))", 7d)]
        [DataRow("SUMPRODUCT(--(A1:A10<2))", 8d)]
        [DataRow("SUM(A1:A10+1)", 16d)]
        [DataRow("SUM(A1:A10*1)", 6d)]
        [DataRow("SUM(2-(A1:A10+1)*3)", -28d)]
        [DataRow("SUM(-(A1:A10+1))", -16d)]
        [DataRow("COUNT(A1:A10*1)", 10d)]
        [DataRow("COUNT(A1:B10*1)", 20d)]
        [DataRow("AVERAGE(A1:A10*1)", 0.6d)]
        [DataRow("MIN(A1:A10*1)", 0d)]
        [DataRow("MAX(1-A1:A10)", 1d)]
        [DataRow("MEDIAN(A1:A10*1)", 0d)]
        [DataRow("SUM(IF(A1:A10=0,1,0))", 7d)]
        [DataRow("SUM({1,2}+A1:B10)", 96d)]
        [DataRow("MAX(A1:A10*{1,-5})", 3d)]
        [DataRow("SUM(IFERROR(A1:A10+A1:A5,100))", 512d)]
        [DataRow("SUM(IFERROR((A1:A4+1)*(B1:B10+1),7))", 252d)]
        [DataRow("SUM(Z1:Z3+1)", 3d)]
        [DataRow("SUM(A4:A9+1)", 6d)]
        [DataRow("ROWS(UNIQUE(A1:A10*1))", 4d)]
        [DataRow("SUM(FREQUENCY(A1:A10*1,A1:A10*1))", 10d)]
        [DataRow("CORREL(A1:A10,B1:B10+0)", 1d)]
        [DataRow("CORREL(A1:A10+0,B1:B10+0)", 1d)]
        [DataRow("RSQ(A1:A10+0,B1:B10)", 1d)]
        [DataRow("SLOPE(B1:B10*1,A1:A10)", 10d)]
        [DataRow("INTERCEPT(A1:A5+1,B1:B5)", 1d)]
        [DataRow("FORECAST(2,A1:A10+0,B1:B10)", 0.2d)]
        [DataRow("COVARIANCE.S(A1:A10+0,B1:B10)", 10d)]
        [DataRow("SUMXMY2(A1:A10+1,B1:B10)", 1029d)]
        [DataRow("T.TEST(A1:A10+0,B1:B10,2,1)", 0.0741799002274486d)]
        [DataRow("SUM(A:A+1)", 1048582d)]
        [DataRow("AVERAGE(A:A*1)", 5.7220458984375E-06d)]
        [DataRow("MAX(1-A:B)", 1d)]
        [DataRow("COUNT(A:B*1)", 2097152d)]
        [DataRow("SUMPRODUCT((A:A=0)*(B:B=0))", 1048573d)]
        public void ShouldIncludeBlankRowsBelowUsedRange(string formula, double expected)
        {
            using (var package = CreatePackage())
            {
                var sheet = package.Workbook.Worksheets[0];
                sheet.Cells["H1"].Formula = formula;
                sheet.Calculate();
                Assert.AreEqual(expected, sheet.Cells["H1"].GetValue<double>(), 1E-9);
                Assert.IsNotInstanceOfType(sheet.Cells["H1"].Value, typeof(ExcelErrorValue));
            }
        }

        [DataTestMethod]
        [DataRow("SUMPRODUCT((Sheet1!A1:A10<2)*1)", 8d)]
        [DataRow("SUM({1,2}+Sheet1!A1:B10)", 96d)]
        [DataRow("AVERAGE(Sheet1!A1:A10*1)", 0.6d)]
        public void ShouldIncludeBlankRowsOnOtherWorksheet(string formula, double expected)
        {
            using (var package = CreatePackage())
            {
                var sheet = package.Workbook.Worksheets.Add("Sheet2");
                sheet.Cells["A1"].Formula = formula;
                sheet.Calculate();
                Assert.AreEqual(expected, sheet.Cells["A1"].GetValue<double>(), 1E-9);
            }
        }

        [DataTestMethod]
        [DataRow("AND(A1:A10>0)", false)]
        [DataRow("OR(A1:A3=0)", false)]
        [DataRow("OR(A1:A10=0)", true)]
        public void ShouldIncludeBlankRowsInLogicalFunctions(string formula, bool expected)
        {
            using (var package = CreatePackage())
            {
                var sheet = package.Workbook.Worksheets[0];
                sheet.Cells["H1"].Formula = formula;
                sheet.Calculate();
                Assert.AreEqual(expected, sheet.Cells["H1"].Value);
            }
        }

        [DataTestMethod]
        [DataRow("CORREL(A1:A3,B1:B4)", eErrorType.NA)]
        [DataRow("SUMXMY2(1,A1:B2)", eErrorType.NA)]
        [DataRow("RSQ(A1:B3,)", eErrorType.Value)]
        [DataRow("PEARSON(A1:A10,1/B1:B10)", eErrorType.Div0)]
        public void ShouldReturnErrorForInvalidPairs(string formula, eErrorType expected)
        {
            using (var package = CreatePackage())
            {
                var sheet = package.Workbook.Worksheets[0];
                sheet.Cells["H1"].Formula = formula;
                sheet.Calculate();
                Assert.AreEqual(ExcelErrorValue.Create(expected), sheet.Cells["H1"].Value);
            }
        }

        [DataTestMethod]
        [DataRow("SUMPRODUCT(--(MID(F1:F10,1,2)=\"ab\"))", 1d)]
        [DataRow("SUM(--ISERROR(MID(\"abcdef\",A1:A10,1)))", 7d)]
        [DataRow("SUM(IFERROR(LN(A1:A10),0))", 1.79175946922805d)]
        [DataRow("COUNT(LOG10(A1:A10))", 3d)]
        [DataRow("COUNT(COT(A1:A10))", 3d)]
        [DataRow("COUNT(NORM.S.INV(P1:P10))", 3d)]
        [DataRow("COUNT(LOGNORM.DIST(A1:A10,2,1,TRUE))", 3d)]
        [DataRow("SUM(--ISNA(TEXTBEFORE(F1:F10,\"b\")))", 7d)]
        [DataRow("SUM(--ISERROR(TEXTAFTER(F1:F10,\"b\",1,0,1)))", 7d)]
        [DataRow("SUM(--ISERROR(TEXTAFTER(F1:F10,\"\",1)))", 0d)]
        [DataRow("SUM(--(TEXTAFTER(\"abc\",\"\",4)=\"abc\"))", 1d)]
        [DataRow("SUM(ARABIC(V1:V10))", 16d)]
        [DataRow("SUM(EVEN(A1:A10))", 8d)]
        [DataRow("SUM(ODD(A1:A10))", 14d)]
        [DataRow("SUM(--ISERROR(ATAN2(A1:A10,A1:A10)))", 7d)]
        [DataRow("SUM(--ISNA(EXACT(F1:F10,F1:F5)))", 5d)]
        [DataRow("SUM(--ISNA(ATAN2(A1:A10+1,A1:A5)))", 5d)]
        [DataRow("NPV(0.1,{1,2}+A1:B10)", 55.701075980452d)]
        [DataRow("NPV(0.1,A1:B10+A1:B1)", 88.1336996747703d)]
        public void ShouldCalculateFunctionsOnBlankRowsBelowUsedRange(string formula, double expected)
        {
            using (var package = CreatePackage())
            {
                var sheet = package.Workbook.Worksheets[0];
                sheet.Cells["H1"].Formula = formula;
                sheet.Calculate();
                Assert.IsNotInstanceOfType(sheet.Cells["H1"].Value, typeof(ExcelErrorValue));
                Assert.AreEqual(expected, sheet.Cells["H1"].GetValue<double>(), 1E-9);
            }
        }

        [TestMethod]
        public void ShouldSpillDifferentValuesPerColumnBelowUsedRange()
        {
            using (var package = CreatePackage())
            {
                var sheet = package.Workbook.Worksheets[0];
                sheet.Cells["H1"].Formula = "{1,2}+A1:B10";
                sheet.Calculate();
                Assert.AreEqual(4d, sheet.Cells["H3"].Value);
                Assert.AreEqual(32d, sheet.Cells["I3"].Value);
                Assert.AreEqual(1d, sheet.Cells["H10"].Value);
                Assert.AreEqual(2d, sheet.Cells["I10"].Value);
            }
        }
    }
}
