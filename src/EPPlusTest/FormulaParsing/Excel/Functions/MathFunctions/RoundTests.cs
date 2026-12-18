/*******************************************************************************
 * You may amend and distribute as you like, but don't remove this header!
 *
 * Required Notice: Copyright (C) EPPlus Software AB. 
 * https://epplussoftware.com
 *
 * This library is free software; you can redistribute it and/or
 * modify it under the terms of the GNU Lesser General Public
 * License as published by the Free Software Foundation; either
 * version 2.1 of the License, or (at your option) any later version.

 * This library is distributed in the hope that it will be useful,
 * but WITHOUT ANY WARRANTY; without even the implied warranty of
 * MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  
 * See the GNU Lesser General Public License for more details.
 *
 * The GNU Lesser General Public License can be viewed at http://www.opensource.org/licenses/lgpl-license.php
 * If you unfamiliar with this license or have questions about it, here is an http://www.gnu.org/licenses/gpl-faq.html
 *
 * All code and executables are provided "" as is "" with no warranty either express or implied. 
 * The author accepts no liability for any damage or loss of business that this product may cause.
 *
 * Code change notes:
 * 
  Date               Author                       Change
 *******************************************************************************
  01/27/2020         EPPlus Software AB       Initial release EPPlus 5
 *******************************************************************************/
using System;
using System.Linq;
using EPPlusTest.FormulaParsing.TestHelpers;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.FormulaParsing;
using OfficeOpenXml.FormulaParsing.Excel.Functions;
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using OfficeOpenXml.FormulaParsing.Exceptions;

namespace EPPlusTest.FormulaParsing.Excel.Functions.MathFunctions
{
	[TestClass]
	public class RoundTests
	{
		[TestMethod]
		public void RoundPositiveToOnesDownLiteral()
		{
			Round round = new Round();
			double value1 = 123.45;
		    int digits = 0;
			var result = round.Execute(new FunctionArgument[]
			{
				new FunctionArgument(value1),
				new FunctionArgument(digits)
			}, ParsingContext.Create());
			Assert.AreEqual(123D, result.Result);
		}
        [TestMethod]
        public void RoundPositiveToOnesUpLiteral()
        {
            Round round = new Round();
            double value1 = 123.65;
            int digits = 0;
            var result = round.Execute(new FunctionArgument[]
            {
                new FunctionArgument(value1),
                new FunctionArgument(digits)
            }, ParsingContext.Create());
            Assert.AreEqual(124D, result.Result);
        }

        [TestMethod]
        public void RoundPositiveToTenthsDownLiteral()
        {
            Round round = new Round();
            double value1 = 123.44;
            int digits = 1;
            var result = round.Execute(new FunctionArgument[]
            {
                new FunctionArgument(value1),
                new FunctionArgument(digits)
            }, ParsingContext.Create());
            Assert.AreEqual(123.4D, result.Result);
        }
        [TestMethod]
        public void RoundPositiveToTenthsUpLiteral()
        {
            Round round = new Round();
            double value1 = 123.456;
            int digits = 1;
            var result = round.Execute(new FunctionArgument[]
            {
                new FunctionArgument(value1),
                new FunctionArgument(digits)
            }, ParsingContext.Create());
            Assert.AreEqual(123.5D, result.Result);
        }
        [TestMethod]
        public void RoundPositiveToTensDownLiteral()
        {
            Round round = new Round();
            double value1 = 124;
            int digits = -1;
            var result = round.Execute(new FunctionArgument[]
            {
                new FunctionArgument(value1),
                new FunctionArgument(digits)
            }, ParsingContext.Create());
            Assert.AreEqual(120D, result.Result);
        }
        [TestMethod]
        public void RoundPositiveToTensUpLiteral()
        {
            Round round = new Round();
            double value1 = 125;
            int digits = -1;
            var result = round.Execute(new FunctionArgument[]
            {
                new FunctionArgument(value1),
                new FunctionArgument(digits)
            }, ParsingContext.Create());
            Assert.AreEqual(130D, result.Result);
        }

        [TestMethod]
        public void RoundNegativeToTensDownLiteral()
        {
            Round round = new Round();
            double value1 = -124;
            int digits = -1;
            var result = round.Execute(new FunctionArgument[]
            {
                new FunctionArgument(value1),
                new FunctionArgument(digits)
            }, ParsingContext.Create());
            Assert.AreEqual(-120D, result.Result);
        }
        [TestMethod]
        public void RoundNegativeToTensUpLiteral()
        {
            Round round = new Round();
            double value1 = -125;
            int digits = -1;
            var result = round.Execute(new FunctionArgument[]
            {
                new FunctionArgument(value1),
                new FunctionArgument(digits)
            }, ParsingContext.Create());
            Assert.AreEqual(-130D, result.Result);
        }
        [TestMethod]
        public void RoundNegativeToTenthsDownLiteral()
        {
            Round round = new Round();
            double value1 = -123.44;
            int digits = 1;
            var result = round.Execute(new FunctionArgument[]
            {
                new FunctionArgument(value1),
                new FunctionArgument(digits)
            }, ParsingContext.Create());
            Assert.AreEqual(-123.4D, result.Result);
        }
        [TestMethod]
        public void RoundNegativeToTenthsUpLiteral()
        {
            Round round = new Round();
            double value1 = -123.456;
            int digits = 1;
            var result = round.Execute(new FunctionArgument[]
            {
                new FunctionArgument(value1),
                new FunctionArgument(digits)
            }, ParsingContext.Create());
            Assert.AreEqual(-123.5D, result.Result);
        }
        [TestMethod]
        public void RoundNegativeMidwayLiteral()
        {
            Round round = new Round();
            double value1 = -123.5;
            int digits = 0;
            var result = round.Execute(new FunctionArgument[]
            {
                new FunctionArgument(value1),
                new FunctionArgument(digits)
            }, ParsingContext.Create());
            Assert.AreEqual(-124D, result.Result);
        }
        [TestMethod]
        public void RoundPositiveMidwayLiteral()
        {
            Round round = new Round();
            double value1 = 123.5;
            int digits = 0;
            var result = round.Execute(new FunctionArgument[]
            {
                new FunctionArgument(value1),
                new FunctionArgument(digits)
            }, ParsingContext.Create());
            Assert.AreEqual(124D, result.Result);
        }

        [TestMethod]
        public void RoundShouldUseFifteenSignificantFigures()
        {
            using(var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Value = 120253.8749999999d;
                sheet.Cells["A2"].Formula = "ROUND(A1,2)";
                sheet.Calculate(opt => opt.PrecisionAndRoundingStrategy = PrecisionAndRoundingStrategy.Excel);
                Assert.AreEqual(120253.88, sheet.Cells["A2"].Value);
                sheet.Calculate(opt => opt.PrecisionAndRoundingStrategy = PrecisionAndRoundingStrategy.DotNet);
                Assert.AreEqual(120253.88, sheet.Cells["A2"].Value); //Changed from 120253.87, 2025-06-26, when changed to type-cast the number to decimal in the ROUND function.
            }
        }

        [TestMethod]
        public void RoundShouldHandleNullValue()
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A2"].Formula = "ROUND(A1,2)";
                sheet.Calculate();
                Assert.AreEqual(0d, sheet.Cells["A2"].Value);
            }
        }

        [TestMethod]
        public void RoundUpShouldHandleNullValue()
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A2"].Formula = "ROUNDUP(A1,2)";
                sheet.Calculate();
                Assert.AreEqual(0d, sheet.Cells["A2"].Value);
            }
        }

        [TestMethod]
        public void RoundDownShouldHandleNullValue()
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A2"].Formula = "ROUNDDOWN(A1,2)";
                sheet.Calculate();
                Assert.AreEqual(0d, sheet.Cells["A2"].Value);
            }
        }

        [TestMethod]
        public void CeilingShouldHandleNullValue()
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A2"].Formula = "CEILING(A1,2)";
                sheet.Calculate();
                Assert.AreEqual(0d, sheet.Cells["A2"].Value);
            }
        }

        [TestMethod]
        public void FloorShouldHandleNullValue()
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A2"].Formula = "FLOOR(A1,2)";
                sheet.Calculate();
                Assert.AreEqual(0d, sheet.Cells["A2"].Value);
            }
        }

        /* MROUND tests */

        [TestMethod]
        public void MroundShouldReturnCorrectResult()
        {
            var func = new Mround();
            var ctx = ParsingContext.Create();

            var args = FunctionsHelper.CreateArgs(333.7, 0.5);
            var result = func.Execute(args, ctx).Result;
            Assert.AreEqual(333.5, result);
        }

        [TestMethod]
        public void MroundShouldHandleNullValue()
        {
            using(var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A2"].Formula = "MROUND(A1,0.5)";
                sheet.Calculate();
                Assert.AreEqual(0d, sheet.Cells["A2"].Value);
            }
        }

        [TestMethod]
        public void RoundDownShouldNotChangeCorrectValues()
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("RoundingDown");
                sheet.Cells["A1"].Value = 17.38d;
                sheet.Cells["A2"].Formula = "ROUNDDOWN(A1,2)";

                sheet.Cells.Calculate();

                Assert.AreEqual(17.38, sheet.Cells["A2"].Value);
            }
        }
        [TestMethod]
        public void RoundTypeCastToDecimalShouldAvoidFloatingPointError()
        {
            using (var package = new ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1"].Formula = "Round(39.285,2)";
                ws.Calculate();
                Assert.AreEqual(39.29, ws.Cells["A1"].Value);
            }
        }

        [TestMethod]
        public void RoundUpAndRoundDownShouldHandleVerySmallAndLargeNumbers()
        {
            // Issue #2643
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Formula = "ROUNDUP(1E-300,0)";
                sheet.Cells["A2"].Formula = "ROUNDDOWN(1E-300,0)";
                sheet.Cells["A3"].Formula = "TRUNC(1E+20,0)";
                sheet.Cells["A4"].Formula = "ROUNDDOWN(-1E+20,-2)";
                sheet.Cells["A5"].Formula = "ROUNDUP(1E+30,0)";
                sheet.Cells["A6"].Formula = "ROUNDUP(-3.14159,1)";
                sheet.Cells["A7"].Formula = "ROUNDDOWN(3.14159,3)";
                sheet.Calculate();
                Assert.AreEqual(1d, System.Convert.ToDouble(sheet.Cells["A1"].Value), 0);
                Assert.AreEqual(0d, System.Convert.ToDouble(sheet.Cells["A2"].Value), 0);
                Assert.AreEqual(1E+20, System.Convert.ToDouble(sheet.Cells["A3"].Value), 0);
                Assert.AreEqual(-1E+20, System.Convert.ToDouble(sheet.Cells["A4"].Value), 0);
                Assert.AreEqual(1E+30, System.Convert.ToDouble(sheet.Cells["A5"].Value), 0);
                Assert.AreEqual(-3.2, System.Convert.ToDouble(sheet.Cells["A6"].Value), 1E-12);
                Assert.AreEqual(3.141, System.Convert.ToDouble(sheet.Cells["A7"].Value), 1E-12);
            }
        }
    }
}
