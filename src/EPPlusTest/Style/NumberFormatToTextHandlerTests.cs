using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;

namespace EPPlusTest.Style
{
    [TestClass]
    public class NumberFormatToTextHandlerTests : TestBase
    {
        [TestMethod]
        public void TextFunctionPassesBuiltInFormatToHandler()
        {
            SwitchToCulture("en-US");
            try
            {
                using (var package = new ExcelPackage())
                {
                    var ws = package.Workbook.Worksheets.Add("Sheet1");
                    ws.Cells["A1"].Value = 1.5;
                    ws.Cells["B1"].Formula = "TEXT(A1,\"0.00\")";

                    NumberFormatToTextArgs formulaArgs = null;
                    string formulaText = null;
                    package.Workbook.NumberFormatToTextHandler = options =>
                    {
                        if (options.FromFormula)
                        {
                            formulaArgs = options;
                            formulaText = options.Text;
                        }
                        return options.Text;
                    };

                    //The new workbook has one cell style, so the built-in id 2 must not be used as a style index.
                    ws.Calculate();

                    Assert.IsNotNull(formulaArgs);
                    Assert.AreEqual(2, formulaArgs.NumberFormat.NumFmtId);
                    Assert.AreEqual("0.00", formulaArgs.NumberFormat.Format);
                    Assert.IsTrue(formulaArgs.NumberFormat.BuildIn);
                    Assert.AreEqual(1, formulaArgs.Row);
                    Assert.AreEqual(2, formulaArgs.Column);
                    Assert.AreEqual("1.50", formulaText);
                    Assert.AreEqual("1.50", ws.Cells["B1"].Value);
                }
            }
            finally
            {
                SwitchBackToCurrentCulture();
            }
        }

        [TestMethod]
        public void TextFunctionPassesCustomFormatToHandler()
        {
            SwitchToCulture("en-US");
            try
            {
                using (var package = new ExcelPackage())
                {
                    var ws = package.Workbook.Worksheets.Add("Sheet1");
                    ws.Cells["A1"].Value = 1.5;
                    ws.Cells["B1"].Formula = "TEXT(A1,\"0.000\")";

                    NumberFormatToTextArgs formulaArgs = null;
                    string formulaText = null;
                    package.Workbook.NumberFormatToTextHandler = options =>
                    {
                        if (options.FromFormula)
                        {
                            formulaArgs = options;
                            formulaText = options.Text;
                        }
                        return options.Text;
                    };

                    ws.Calculate();

                    Assert.IsNotNull(formulaArgs);
                    Assert.AreEqual(-1, formulaArgs.NumberFormat.NumFmtId);
                    Assert.AreEqual("0.000", formulaArgs.NumberFormat.Format);
                    Assert.IsFalse(formulaArgs.NumberFormat.BuildIn);
                    Assert.AreEqual("1.500", formulaText);
                    Assert.AreEqual("1.500", ws.Cells["B1"].Value);
                }
            }
            finally
            {
                SwitchBackToCurrentCulture();
            }
        }

        [TestMethod]
        public void TextFunctionReturnsValueErrorForInvalidFormatWithHandler()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1"].Value = 1.5;
                ws.Cells["B1"].Formula = "TEXT(A1,\"[Foo]0.00\")";

                var calledFromFormula = false;
                package.Workbook.NumberFormatToTextHandler = options =>
                {
                    if (options.FromFormula)
                    {
                        calledFromFormula = true;
                    }
                    return options.Text;
                };

                ws.Calculate();

                Assert.IsFalse(calledFromFormula);
                Assert.IsInstanceOfType(ws.Cells["B1"].Value, typeof(ExcelErrorValue));
                Assert.AreEqual(eErrorType.Value, ((ExcelErrorValue)ws.Cells["B1"].Value).Type);
            }
        }

        [TestMethod]
        public void TextFunctionReturnsValueErrorForInvalidFormatWithoutHandler()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1"].Value = 1.5;
                ws.Cells["B1"].Formula = "TEXT(A1,\"[Foo]0.00\")";

                ws.Calculate();

                Assert.IsInstanceOfType(ws.Cells["B1"].Value, typeof(ExcelErrorValue));
                Assert.AreEqual(eErrorType.Value, ((ExcelErrorValue)ws.Cells["B1"].Value).Type);
            }
        }
    }
}
