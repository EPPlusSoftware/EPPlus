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
using System.Text;
using System.Collections.Generic;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml.FormulaParsing;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Text;
using EPPlusTest.FormulaParsing.TestHelpers;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.FormulaParsing.Excel.Functions;
using OfficeOpenXml;
using System.Globalization;
using System.Threading;

namespace EPPlusTest.Excel.Functions.Text
{
    [TestClass]
    public class TextFunctionsTests
    {
        private ParsingContext _parsingContext = ParsingContext.Create();

        [TestMethod]
        public void CStrShouldConvertNumberToString()
        {
            var func = new CStr();
            var result = func.Execute(FunctionsHelper.CreateArgs(1), _parsingContext);
            Assert.AreEqual(DataType.String, result.DataType);
            Assert.AreEqual("1", result.Result);
        }

        [TestMethod]
        public void LenShouldReturnStringsLength()
        {
            var func = new Len();
            var result = func.Execute(FunctionsHelper.CreateArgs("abc"), _parsingContext);
            Assert.AreEqual(3d, result.Result);
        }

        [TestMethod]
        public void LowerShouldReturnLowerCaseString()
        {
            var func = new Lower();
            var result = func.Execute(FunctionsHelper.CreateArgs("ABC"), _parsingContext);
            Assert.AreEqual("abc", result.Result);
        }

        [TestMethod]
        public void UpperShouldReturnUpperCaseString()
        {
            var func = new Upper();
            var result = func.Execute(FunctionsHelper.CreateArgs("abc"), _parsingContext);
            Assert.AreEqual("ABC", result.Result);
        }

        [TestMethod]
        public void LeftShouldReturnSubstringFromLeft()
        {
            var func = new Left();
            var result = func.Execute(FunctionsHelper.CreateArgs("abcd", 2), _parsingContext);
            Assert.AreEqual("ab", result.Result);
        }

        [TestMethod]
        public void RightShouldReturnSubstringFromRight()
        {
            var func = new Right();
            var result = func.Execute(FunctionsHelper.CreateArgs("abcd", 2), _parsingContext);
            Assert.AreEqual("cd", result.Result);
        }

        [TestMethod]
        public void MidShouldReturnSubstringAccordingToParams()
        {
            var func = new Mid();
            var result = func.Execute(FunctionsHelper.CreateArgs("abcd", 1, 2), _parsingContext);
            Assert.AreEqual("ab", result.Result);
        }

        [TestMethod]
        public void ReplaceShouldReturnAReplacedStringAccordingToParamsWhenStartIxIs1()
        {
            var func = new Replace();
            var result = func.Execute(FunctionsHelper.CreateArgs("testar", 1, 2, "hej"), _parsingContext);
            Assert.AreEqual("hejstar", result.Result);
        }

        [TestMethod]
        public void ReplaceShouldReturnAReplacedStringAccordingToParamsWhenStartIxIs3()
        {
            var func = new Replace();
            var result = func.Execute(FunctionsHelper.CreateArgs("testar", 3, 3, "hej"), _parsingContext);
            Assert.AreEqual("tehejr", result.Result);
        }

        [TestMethod]
        public void ReplaceShouldHandleNumCharsLargerThanTextLength()
        {
            var func = new Replace();
            var result = func.Execute(FunctionsHelper.CreateArgs("OLDTEXT", 5, 20, "NEW"), _parsingContext);
            Assert.AreEqual("OLDTNEW", result.Result);
        }

        [TestMethod]
        public void SubstituteShouldReturnAReplacedStringAccordingToParamsWhen()
        {
            var func = new Substitute();
            var result = func.Execute(FunctionsHelper.CreateArgs("testar testar", "es", "xx"), _parsingContext);
            Assert.AreEqual("txxtar txxtar", result.Result);
        }

        [TestMethod]
        public void ConcatenateShouldConcatenateThreeStrings()
        {
            var func = new Concatenate();
            var result = func.Execute(FunctionsHelper.CreateArgs("One", "Two", "Three"), _parsingContext);
            Assert.AreEqual("OneTwoThree", result.Result);
        }

        [TestMethod]
        public void ConcatenateShouldConcatenateStringWithInt()
        {
            var func = new Concatenate();
            var result = func.Execute(FunctionsHelper.CreateArgs(1, "Two"), _parsingContext);
            Assert.AreEqual("1Two", result.Result);
        }

        [TestMethod]
        public void ConcatShouldReturnValErrorIfMoreThan254Args()
        {
            var func = new Concat();
            List<object> args = new List<object>();
            for(var i = 0; i < 255;  i++)
            {
                args.Add("arg " + i);
            }
            var result = func.Execute(FunctionsHelper.CreateArgs(args.ToArray()), _parsingContext);
            Assert.AreEqual("#VALUE!", result.Result.ToString());
        }

        [TestMethod]
        public void ExactShouldReturnTrueWhenTwoEqualStrings()
        {
            var func = new Exact();
            var result = func.Execute(FunctionsHelper.CreateArgs("abc", "abc"), _parsingContext);
            Assert.IsTrue((bool)result.Result);
        }

        [TestMethod]
        public void ExactShouldReturnTrueWhenEqualStringAndDouble()
        {
            var func = new Exact();
            var result = func.Execute(FunctionsHelper.CreateArgs("1", 1d), _parsingContext);
            Assert.IsTrue((bool)result.Result);
        }

        [TestMethod]
        public void ExactShouldReturnFalseWhenStringAndNull()
        {
            var func = new Exact();
            var result = func.Execute(FunctionsHelper.CreateArgs("1", null), _parsingContext);
            Assert.IsFalse((bool)result.Result);
        }

        [TestMethod]
        public void TextFunctionsShouldTruncateDecimalArguments()
        {
            // Issue #2643
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Formula = "LEFT(\"Hello\",2.9)";
                sheet.Cells["A2"].Formula = "REPT(\"X\",3.5)";
                sheet.Cells["A3"].Formula = "MID(\"Hello\",1.9,2.9)";
                sheet.Calculate();
                Assert.AreEqual("He", sheet.Cells["A1"].Value);
                Assert.AreEqual("XXX", sheet.Cells["A2"].Value);
                Assert.AreEqual("He", sheet.Cells["A3"].Value);
            }
        }

        [TestMethod]
        public void ExactShouldReturnFalseWhenTwoEqualStringsWithDifferentCase()
        {
            var func = new Exact();
            var result = func.Execute(FunctionsHelper.CreateArgs("abc", "Abc"), _parsingContext);
            Assert.IsFalse((bool)result.Result);
        }

        [TestMethod]
        public void FindShouldReturnIndexOfFoundPhrase()
        {
            var func = new Find();
            var result = func.Execute(FunctionsHelper.CreateArgs("hopp", "hej hopp"), _parsingContext);
            Assert.AreEqual(5, result.Result);
        }

        [TestMethod]
        public void FindShouldReturnIndexOfFoundPhraseBasedOnStartIndex()
        {
            var func = new Find();
            var result = func.Execute(FunctionsHelper.CreateArgs("hopp", "hopp hopp", 2), _parsingContext);
            Assert.AreEqual(6, result.Result);
        }

        [TestMethod]
        public void ProperShouldSetFirstLetterToUpperCase()
        {
            var func = new Proper();
            var result = func.Execute(FunctionsHelper.CreateArgs("this IS A tEst.wi3th SOME w0rds östEr"), _parsingContext);
            Assert.AreEqual("This Is A Test.Wi3Th Some W0Rds Öster", result.Result);
        }

        [TestMethod]
        public void HyperLinkShouldReturnArgIfOneArgIsSupplied()
        {
            var func = new Hyperlink();
            var result = func.Execute(FunctionsHelper.CreateArgs("http://epplus.codeplex.com"), _parsingContext);
            Assert.AreEqual("http://epplus.codeplex.com", result.Result);
        }

        [TestMethod]
        public void HyperLinkShouldReturnLastArgIfTwoArgsAreSupplied()
        {
            var func = new Hyperlink();
            var result = func.Execute(FunctionsHelper.CreateArgs("http://epplus.codeplex.com", "EPPlus"), _parsingContext);
            Assert.AreEqual("EPPlus", result.Result);
        }

        [TestMethod]
        public void TrimShouldReturnDataTypeString()
        {
            var func = new Trim();
            var result = func.Execute(FunctionsHelper.CreateArgs(" epplus "), _parsingContext);
            Assert.AreEqual(DataType.String, result.DataType);
        }

        [TestMethod]
        public void TrimShouldTrimFromBothEnds()
        {
            var func = new Trim();
            var result = func.Execute(FunctionsHelper.CreateArgs(" epplus "), _parsingContext);
            Assert.AreEqual("epplus", result.Result);
        }

        [TestMethod]
        public void TrimShouldTrimMultipleSpaces()
        {
            var func = new Trim();
            var result = func.Execute(FunctionsHelper.CreateArgs(" epplus    5 "), _parsingContext);
            Assert.AreEqual("epplus 5", result.Result);
        }

        [TestMethod]
        public void CleanShouldReturnDataTypeString()
        {
            var func = new Clean();
            var result = func.Execute(FunctionsHelper.CreateArgs("epplus"), _parsingContext);
            Assert.AreEqual(DataType.String, result.DataType);
        }

        [TestMethod]
        public void CleanShouldRemoveNonPrintableChars()
        {
            var input = new StringBuilder();
            for(var x = 1; x < 32; x++)
            {
                input.Append((char)x);
            }
            input.Append("epplus");
            var func = new Clean();
            var result = func.Execute(FunctionsHelper.CreateArgs(input.ToString()), _parsingContext);
            Assert.AreEqual("epplus", result.Result);
        }

        [TestMethod]
        public void UnicodeShouldReturnCorrectCode()
        {
            var func = new Unicode();
            
            var result = func.Execute(FunctionsHelper.CreateArgs("B"), _parsingContext);
            Assert.AreEqual(66, result.Result);

            result = func.Execute(FunctionsHelper.CreateArgs("a"), _parsingContext);
            Assert.AreEqual(97, result.Result);
        }

        [TestMethod]
        public void UnicharShouldReturnCorrectChar()
        {
            var func = new Unichar();

            var result = func.Execute(FunctionsHelper.CreateArgs(66), _parsingContext);
            Assert.AreEqual("B", result.Result);

            result = func.Execute(FunctionsHelper.CreateArgs(97), _parsingContext);
            Assert.AreEqual("a", result.Result);
        }

        [TestMethod]
        public void UnicharShouldReturnCorrectResultNumeric()
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Value = 178;

                sheet.Cells["B2"].Formula = "UNICHAR(A1)";
                sheet.Calculate();

                var result = sheet.Cells["B2"].Value;
                Assert.AreEqual("²", result);
            }
        }

        [TestMethod]
        public void NumberValueWithEmptyStringShouldReturn0()
        {
            var func = new NumberValue();
            var result = func.Execute(FunctionsHelper.CreateArgs(""), _parsingContext);
            Assert.AreEqual(0d, result.Result);
        }

        [TestMethod]
        public void NumberValueShouldCastIntegerValue()
        {
            var func = new NumberValue();
            var result = func.Execute(FunctionsHelper.CreateArgs("1000"), _parsingContext);
            Assert.AreEqual(1000d, result.Result);
        }

        [TestMethod]
        public void NumberValueShouldCastDecinalValueWithCurrentCulture()
        {
            var currentCulture =  CultureInfo.CurrentCulture;
            Thread.CurrentThread.CurrentCulture = new CultureInfo("en-US");
            var input = $"1{CultureInfo.CurrentCulture.NumberFormat.NumberGroupSeparator}000{CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator}15";
            var func = new NumberValue();
            var result = func.Execute(FunctionsHelper.CreateArgs(input), _parsingContext);
            Assert.AreEqual(1000.15d, result.Result);
            Thread.CurrentThread.CurrentCulture = currentCulture;
        }

        [TestMethod]
        public void NumberValueDifferingFromCurrentCultureOrUsCultureShouldStillWork()
        {
            var currentCulture = CultureInfo.CurrentCulture;
            Thread.CurrentThread.CurrentCulture = new CultureInfo("de-DE");
            var input = $"1{"."}000{","}15";
            var func = new NumberValue();

            var args = FunctionsHelper.CreateArgs(input, ",",".");
            var result2 = func.Execute(args, _parsingContext);
            Assert.AreEqual(1000.15d, result2.Result);
            Thread.CurrentThread.CurrentCulture = currentCulture;
        }

        [TestMethod]
        public void SearchShouldSupportWildcards()
        {
            // Issue #2643
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Formula = "SEARCH(\"m?r\",\"Profit Margin\")";
                sheet.Cells["A2"].Formula = "SEARCH(\"p*t\",\"Profit Margin\")";
                sheet.Cells["A3"].Formula = "SEARCH(\"~?\",\"what? yes\")";
                sheet.Cells["A4"].Formula = "SEARCH(\"M*n\",\"Profit Margin\",2)";
                sheet.Cells["A5"].Formula = "SEARCH(\"x?\",\"abc\")";
                sheet.Calculate();
                Assert.AreEqual(8d, System.Convert.ToDouble(sheet.Cells["A1"].Value), 0);
                Assert.AreEqual(1d, System.Convert.ToDouble(sheet.Cells["A2"].Value), 0);
                Assert.AreEqual(5d, System.Convert.ToDouble(sheet.Cells["A3"].Value), 0);
                Assert.AreEqual(8d, System.Convert.ToDouble(sheet.Cells["A4"].Value), 0);
                Assert.AreEqual(ExcelErrorValue.Create(eErrorType.Value), sheet.Cells["A5"].Value);
            }
        }

        [TestMethod]
        public void ValueShouldHandleCurrencyAndRejectInvalidNumbers()
        {
            // Issue #2643
            var culture = System.Threading.Thread.CurrentThread.CurrentCulture;
            System.Threading.Thread.CurrentThread.CurrentCulture = new System.Globalization.CultureInfo("en-US");
            try
            {
                using (var package = new ExcelPackage())
                {
                    var sheet = package.Workbook.Worksheets.Add("test");
                    sheet.Cells["A1"].Formula = "VALUE(\"$1,000\")";
                    sheet.Cells["A2"].Formula = "VALUE(\"1.2.3\")";
                    sheet.Cells["A3"].Formula = "VALUE(\"1,234.5\")";
                    sheet.Calculate();
                    Assert.AreEqual(1000d, System.Convert.ToDouble(sheet.Cells["A1"].Value), 0);
                    Assert.AreEqual(ExcelErrorValue.Create(eErrorType.Value), sheet.Cells["A2"].Value);
                    Assert.AreEqual(1234.5, System.Convert.ToDouble(sheet.Cells["A3"].Value), 1E-12);
                }
            }
            finally
            {
                System.Threading.Thread.CurrentThread.CurrentCulture = culture;
            }
        }

        [TestMethod]
        public void FixedShouldRoundHalfAwayFromZero()
        {
            // Issue #2643
            var culture = System.Threading.Thread.CurrentThread.CurrentCulture;
            System.Threading.Thread.CurrentThread.CurrentCulture = new System.Globalization.CultureInfo("en-US");
            try
            {
                using (var package = new ExcelPackage())
                {
                    var sheet = package.Workbook.Worksheets.Add("test");
                    sheet.Cells["A1"].Formula = "FIXED(125.45,-1)";
                    sheet.Cells["A2"].Formula = "FIXED(2.5,0)";
                    sheet.Cells["A3"].Formula = "FIXED(-2.5,0)";
                    sheet.Cells["A4"].Formula = "FIXED(1.005,2)";
                    sheet.Cells["A5"].Formula = "FIXED(1234.567,1)";
                    sheet.Cells["A6"].Formula = "FIXED(1234.567,1,TRUE)";
                    sheet.Calculate();
                    Assert.AreEqual("130", sheet.Cells["A1"].Value);
                    Assert.AreEqual("3", sheet.Cells["A2"].Value);
                    Assert.AreEqual("-3", sheet.Cells["A3"].Value);
                    Assert.AreEqual("1.01", sheet.Cells["A4"].Value);
                    Assert.AreEqual("1,234.6", sheet.Cells["A5"].Value);
                    Assert.AreEqual("1234.6", sheet.Cells["A6"].Value);
                }
            }
            finally
            {
                System.Threading.Thread.CurrentThread.CurrentCulture = culture;
            }
        }

        [TestMethod]
        public void NumberValueInternalLogicCurrencyAndDoubleParse()
        {
            //This logic is used to make 
            var cultureInfo = new CultureInfo("en-US", true);
            cultureInfo.NumberFormat.NumberGroupSeparator = ".";
            cultureInfo.NumberFormat.NumberDecimalSeparator = ",";

            var input = $"1{"."}000{","}15";

            //Using NumberStyles.Any will consider this as a currency and fail to parse
            var successFirst = double.TryParse(input, NumberStyles.Any, cultureInfo, out double result);

            Assert.IsFalse(successFirst);
            Assert.AreNotEqual(1000.15, result);

            cultureInfo.NumberFormat.CurrencyGroupSeparator = ".";
            cultureInfo.NumberFormat.CurrencyDecimalSeparator = ",";

            //Setting the currency causes it to work correctly
            var successSecond = double.TryParse(input, NumberStyles.Any, cultureInfo, out double currencyResult);

            Assert.IsTrue(successSecond);
            Assert.AreEqual(1000.15, currencyResult);
        }

        [TestMethod]
        public void NumberValueShouldCastDecinalValueWithSeparators()
        {
            var input = $"1,000.15";
            var func = new NumberValue();
            var result = func.Execute(FunctionsHelper.CreateArgs(input, ".", ","), _parsingContext);
            Assert.AreEqual(1000.15d, result.Result);
        }

        [TestMethod]
        public void NumberValueShouldHandlePercentage()
        {
            var input = $"1,000.15%";
            var func = new NumberValue();
            var result = func.Execute(FunctionsHelper.CreateArgs(input, ".", ","), _parsingContext);
            Assert.AreEqual(10.0015d, result.Result);
        }

        [TestMethod]
        public void NumberValueShouldHandleMultiplePercentage()
        {
            var input = $"1,000.15%%";
            var func = new NumberValue();
            var result = func.Execute(FunctionsHelper.CreateArgs(input, ".", ","), _parsingContext);
            var r = System.Math.Round((double)result.Result, 15);
            Assert.AreEqual(0.100015d, r);
        }

        [TestMethod]
        public void TextjoinShouldReturnCorrectResult_IgnoreEmpty()
        {
            using(var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Value = "Hello";
                sheet.Cells["A2"].Value = "world";
                sheet.Cells["A3"].Value = "";
                sheet.Cells["A4"].Value = "!";
                sheet.Cells["A5"].Formula = "TEXTJOIN(\" \", TRUE, A1:A4)";
                sheet.Calculate();
                Assert.AreEqual("Hello world !", sheet.Cells["A5"].Value);
            }
        }

        [TestMethod]
        public void TextjoinShouldReturnCorrectResult_AllowEmpty()
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Value = "Hello";
                sheet.Cells["A2"].Value = "world";
                sheet.Cells["A3"].Value = "";
                sheet.Cells["A4"].Value = "!";
                sheet.Cells["A5"].Formula = "TEXTJOIN(\".\", False, A1:A4, \"how are you?\")";
                sheet.Calculate();
                Assert.AreEqual("Hello.world..!.how are you?", sheet.Cells["A5"].Value);
            }
        }

        [TestMethod]
        public void DollarShouldReturnCorrectResult()
        {
            var expected = 123.46.ToString("C", CultureInfo.CurrentCulture);
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Value = 123.456;
                sheet.Cells["A2"].Formula = "DOLLAR(A1)";
                sheet.Calculate();
                Assert.AreEqual(expected, sheet.Cells["A2"].Value);

                expected = 123.5.ToString("C1", CultureInfo.CurrentCulture);
                sheet.Cells["A2"].Formula = "DOLLAR(A1, 1)";
                sheet.Calculate();
                Assert.AreEqual(expected, sheet.Cells["A2"].Value);

                expected = 123.ToString("C0", CultureInfo.CurrentCulture);
                sheet.Cells["A2"].Formula = "DOLLAR(A1, 0)";
                sheet.Calculate();
                Assert.AreEqual(expected, sheet.Cells["A2"].Value);

                expected = 120.ToString("C0", CultureInfo.CurrentCulture);
                sheet.Cells["A2"].Formula = "DOLLAR(A1, -1)";
                sheet.Calculate();
                Assert.AreEqual(expected, sheet.Cells["A2"].Value);
            }
        }

        [TestMethod]
        public void ValueShouldReturnCorrectResult()
        {
            var cc = Thread.CurrentThread.CurrentCulture;
            Thread.CurrentThread.CurrentCulture = new CultureInfo("EN-US");
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Value = "1,234,567.89";
                sheet.Cells["A2"].Formula = "VALUE(A1)";
                sheet.Calculate();
                Assert.AreEqual(1234567.89, sheet.Cells["A2"].Value);
            }
            Thread.CurrentThread.CurrentCulture = cc;
        }

        [TestMethod]
        public void FindWithEmptyFindTextShouldReturnStartNum()
        {
            // Issue #2643
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Formula = "FIND(\"\",\"abc\",3)";
                sheet.Cells["A2"].Formula = "FIND(\"\",\"abc\")";
                sheet.Cells["A3"].Formula = "FIND(\"b\",\"abc\")";
                sheet.Cells["A4"].Formula = "FIND(\"\",\"abc\",5)";
                sheet.Calculate();
                Assert.AreEqual(3d, System.Convert.ToDouble(sheet.Cells["A1"].Value), 0);
                Assert.AreEqual(1d, System.Convert.ToDouble(sheet.Cells["A2"].Value), 0);
                Assert.AreEqual(2d, System.Convert.ToDouble(sheet.Cells["A3"].Value), 0);
                Assert.AreEqual(ExcelErrorValue.Create(eErrorType.Value), sheet.Cells["A4"].Value);
            }
        }

        [TestMethod]
        public void UnicharAndUnicodeShouldHandleAllCodePoints()
        {
            // Issue #2643
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Formula = "UNICHAR(40000)";
                sheet.Cells["A2"].Formula = "ISERROR(UNICHAR(1114112))";
                sheet.Cells["A3"].Formula = "UNICHAR(0)";
                sheet.Cells["A4"].Formula = "UNICODE(UNICHAR(128512))";
                sheet.Cells["A5"].Formula = "UNICODE(\"A\")";
                sheet.Calculate();
                Assert.AreEqual("\u9C40", sheet.Cells["A1"].Value);
                Assert.AreEqual(true, sheet.Cells["A2"].Value);
                Assert.AreEqual(ExcelErrorValue.Create(eErrorType.Value), sheet.Cells["A3"].Value);
                Assert.AreEqual(128512d, System.Convert.ToDouble(sheet.Cells["A4"].Value), 0);
                Assert.AreEqual(65d, System.Convert.ToDouble(sheet.Cells["A5"].Value), 0);
            }
        }
    }
}
