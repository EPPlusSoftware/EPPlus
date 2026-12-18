using EPPlusTest.FormulaParsing.TestHelpers;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.FormulaParsing;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.FormulaParsing.ExcelUtilities;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EPPlusTest.FormulaParsing.Excel.Functions.MathFunctions
{
    [TestClass]
    public class CeilingTests
    {
        private ParsingContext _parsingContext;

        [TestInitialize]
        public void Initialize()
        {
            _parsingContext = ParsingContext.Create();
        }

        [TestMethod]
        public void CeilingShouldReturnTheNumberWhenItIsAMultipleOfSignificanceLowerThan1()
        {
            // 22.35 is a multiple of 0.01, Excel returns 22.35 (issue #2643).
            var expectedValue = 22.35d;
            var func = new Ceiling();
            var args = FunctionsHelper.CreateArgs(22.35d, 0.01);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(expectedValue, result.Result);
        }

        [TestMethod]
        public void CeilingBugTest1()
        {
            var expectedValue = 100d;
            var func = new Ceiling();
            var args = FunctionsHelper.CreateArgs(100d, 100d);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(expectedValue, result.Result);
        }
        [TestMethod]
        public void CeilingBugTest2()
        {
            var expectedValue = 12000d;
            var func = new Ceiling();
            var args = FunctionsHelper.CreateArgs(12000d, 1000d);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(expectedValue, result.Result);
        }

        [TestMethod]
        public void CeilingShouldRoundTowardsZeroIfSignificanceAndNumberIsMinus0point1()
        {
            var expectedValue = -22.4d;
            var func = new Ceiling();
            var args = FunctionsHelper.CreateArgs(-22.35d, -0.1);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(expectedValue, System.Math.Round((double)result.Result, 2));
        }

        [TestMethod]
        public void CeilingShouldRoundUpAccordingToParamsSignificanceIs1()
        {
            var expectedValue = 23d;
            var func = new Ceiling();
            var args = FunctionsHelper.CreateArgs(22.35d, 1);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(expectedValue, result.Result);
        }

        [TestMethod]
        public void CeilingShouldRoundUpAccordingToParamsSignificanceIs10()
        {
            var expectedValue = 30d;
            var func = new Ceiling();
            var args = FunctionsHelper.CreateArgs(22.35d, 10);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(expectedValue, result.Result);
        }

        [TestMethod]
        public void CeilingShouldRoundTowardsZeroIfSignificanceAndNumberIsNegative()
        {
            var expectedValue = -30d;
            var func = new Ceiling();
            var args = FunctionsHelper.CreateArgs(-22.35d, -10);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(expectedValue, result.Result);
        }

        [TestMethod]
        public void CeilingShouldThrowExceptionIfNumberIsPositiveAndSignificanceIsNegative()
        {
            var expectedValue = ExcelErrorValue.Parse("#NUM!");
            var func = new Ceiling();
            var args = FunctionsHelper.CreateArgs(22.35d, -1);
            var result = func.Execute(args, _parsingContext).Result;
            Assert.AreEqual(expectedValue, result);
        }

        // CEILING.PRECISE
        [TestMethod]
        public void CeilingPreciseShouldHandleSingleArg()
        {
            var func = new CeilingPrecise();

            var args = FunctionsHelper.CreateArgs(6.1);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(7d, result.Result);
        }
        [TestMethod]
        public void CeilingPreciseFunctionsShouldHandeNullArgs()
        {
            var func = new CeilingPrecise();

            var args = FunctionsHelper.CreateArgs(6.1, null);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(7d, result.Result);
        }
        [TestMethod]
        public void CeilingFunctionsShouldHandeNullArgs()
        {
            var func = new Ceiling();

            var args = FunctionsHelper.CreateArgs(6.1, null, null);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(0d, result.Result);
        }
        [TestMethod]
        public void CeilingMathFunctionsShouldHandeNullArgs()
        {
            var func = new CeilingMath();

            var args = FunctionsHelper.CreateArgs(6.1, null);
            var result = func.Execute(args, _parsingContext);
            Assert.AreEqual(7d, result.Result);
        }
        [TestMethod]
        public void CeilingMathShouldReturnCorrectResult()
        {
            var func = new CeilingMath();

            var args = FunctionsHelper.CreateArgs(15.25);
            var result = func.Execute(args, _parsingContext).Result;
            Assert.AreEqual(16d, result);

            args = FunctionsHelper.CreateArgs(15.25, 0.1);
            result = func.Execute(args, _parsingContext).Result;
            Assert.AreEqual(15.3d, result);

            args = FunctionsHelper.CreateArgs(15.25, 5);
            result = func.Execute(args, _parsingContext).Result;
            Assert.AreEqual(20d, result);

            args = FunctionsHelper.CreateArgs(-15.25, 1);
            result = func.Execute(args, _parsingContext).Result;
            Assert.AreEqual(-15d, result);

            args = FunctionsHelper.CreateArgs(-15.25, 1, 1);
            result = func.Execute(args, _parsingContext).Result;
            Assert.AreEqual(-16d, result);

            args = FunctionsHelper.CreateArgs(-15.25, 10);
            result = func.Execute(args, _parsingContext).Result;
            Assert.AreEqual(-10d, result);
        }

        [TestMethod]
        public void CeilingShouldHandleFloatingPointMultiples()
        {
            // Issue #2643
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Formula = "CEILING(1.5,0.1)";
                sheet.Cells["A2"].Formula = "CEILING(4.3,0.1)";
                sheet.Cells["A3"].Formula = "CEILING(1.51,0.1)";
                sheet.Calculate();
                Assert.AreEqual(1.5, System.Convert.ToDouble(sheet.Cells["A1"].Value), 1E-12);
                Assert.AreEqual(4.3, System.Convert.ToDouble(sheet.Cells["A2"].Value), 1E-12);
                Assert.AreEqual(1.6, System.Convert.ToDouble(sheet.Cells["A3"].Value), 1E-12);
            }
        }
    }
}
