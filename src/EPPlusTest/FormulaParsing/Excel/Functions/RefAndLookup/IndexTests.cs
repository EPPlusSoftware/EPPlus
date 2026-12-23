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
using System.IO;
using EPPlusTest.FormulaParsing.TestHelpers;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.FormulaParsing;
using OfficeOpenXml.FormulaParsing.Excel.Functions.RefAndLookup;
using OfficeOpenXml.FormulaParsing.Ranges;

namespace EPPlusTest.FormulaParsing.Excel.Functions.RefAndLookup
{
    [TestClass]
    public class IndexTests
    {
        private ParsingContext _parsingContext;
        private ExcelPackage _package;
        private ExcelWorksheet _worksheet;

        [TestInitialize]
        public void Initialize()
        {
            _parsingContext = ParsingContext.Create();
            _package = new ExcelPackage(new MemoryStream());
            _worksheet = _package.Workbook.Worksheets.Add("test");
        }

        [TestCleanup]
        public void Cleanup()
        {
            _package.Dispose();
        }
        
        [TestMethod]
        public void Index_Should_Return_Value_By_Index()
        {
            var func = new Index();
            var r = new InMemoryRange(new RangeDefinition(3,1));
            r.SetValue(0, 0, 1);
            r.SetValue(1, 0, 2);
            r.SetValue(2, 0, 5);
            var result = func.Execute(
                FunctionsHelper.CreateArgs(
                    r,
                    3
                    ),_parsingContext);
            Assert.AreEqual(5, result.Result);
        }

        [TestMethod]
        public void Index_Should_Handle_SingleRange()
        {
            _worksheet.Cells["A1"].Value = 1d;
            _worksheet.Cells["A2"].Value = 3d;
            _worksheet.Cells["A3"].Value = 5d;

            _worksheet.Cells["A4"].Formula = "INDEX(A1:A3,3)";

            _worksheet.Calculate();

            Assert.AreEqual(5d, _worksheet.Cells["A4"].Value);
        }

        [TestMethod]
        public void Index_Should_Handle_SingleRange_Columnwise()
        {
            _worksheet.Cells["A1"].Value = 1d;
            _worksheet.Cells["B1"].Value = 3d;
            _worksheet.Cells["C1"].Value = 5d;

            _worksheet.Cells["A2"].Formula = "INDEX(A1:V1,3)";

            _worksheet.Calculate();

            Assert.AreEqual(5d, _worksheet.Cells["A2"].Value);
        }

        [TestMethod]
        public void Index_SameColumn()
        {
            _worksheet.Cells["A1"].Value = "value";
            _worksheet.Cells["A2"].Formula = "INDEX(A:A,1,1)";

            _worksheet.Calculate();

            Assert.AreEqual("value", _worksheet.Cells["A2"].Value);
        }

        [TestMethod]
        public void Index_With_Match()
        {
            _worksheet.Cells["A1"].Value = "key1";
            _worksheet.Cells["A2"].Value = "key2";
            _worksheet.Cells["B1"].Value = "value_to_match";
            _worksheet.Cells["B2"].Formula = "INDEX($B:$B, MATCH(\"key1\", $A:$A, FALSE), 1)";

            _worksheet.Calculate();

            Assert.AreEqual("value_to_match", _worksheet.Cells["B2"].Value);
        }

        [TestMethod]
        public void ShouldHandleSingleValue()
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Value = "asdf";
                sheet.Cells["A2"].Formula = "INDEX(A1,1)";
                sheet.Calculate();
                Assert.AreEqual("asdf", sheet.Cells["A2"].Value);
            }
        }

        [TestMethod]
        public void ShouldHandleSingleValue_IndexOutOfRange()
        {
            using (var package = new ExcelPackage())
            {
                var sheet = package.Workbook.Worksheets.Add("test");
                sheet.Cells["A1"].Value = "asdf";
                sheet.Cells["A2"].Formula = "INDEX(A1,2)";
                sheet.Calculate();
                Assert.AreEqual("#REF!", sheet.Cells["A2"].Value.ToString());
            }
        }

        [TestMethod]
        public void ShouldUseRowIxAsColIxIfOnlyOneRow()
        {
            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["B1"].Value = 2;
            _worksheet.Cells["A2"].Formula = "INDEX(A1:B1,2)";
            _worksheet.Calculate();
            Assert.AreEqual(2, _worksheet.Cells["A2"].Value);
        }

        [TestMethod]
        public void ShouldReturnRefIfNoColIxMoreThanOneRow()
        {
            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["B1"].Value = 2;
            _worksheet.Cells["A2"].Value = 3;
            _worksheet.Cells["B2"].Value = 4;
            _worksheet.Cells["A4"].Formula = "INDEX(A1:B2,2)";
            _worksheet.Calculate();
            Assert.AreEqual(ExcelErrorValue.Create(eErrorType.Ref), _worksheet.Cells["A4"].Value);
        }

        [TestMethod]
        public void ShouldHandleRowNoAsArray()
        {
            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["B1"].Value = 2;
            _worksheet.Cells["A2"].Value = 3;
            _worksheet.Cells["B2"].Value = 4;
            _worksheet.Cells["D1"].Value = 1;
            _worksheet.Cells["D2"].Value = 2;
            _worksheet.Cells["A4"].Formula = "INDEX(A1:B2,D1:D2,2)";
            _worksheet.Calculate();
            Assert.AreEqual(2, _worksheet.Cells["A4"].Value);
            Assert.AreEqual(4, _worksheet.Cells["A5"].Value);
        }

        [TestMethod]
        public void ShouldHandleRowNoAndColNoAsArrays()
        {
            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["B1"].Value = 2;
            _worksheet.Cells["A2"].Value = 3;
            _worksheet.Cells["B2"].Value = 4;
            _worksheet.Cells["D1"].Value = 1;
            _worksheet.Cells["D2"].Value = 2;
            _worksheet.Cells["F1"].Value = 1;
            _worksheet.Cells["G1"].Value = 2;
            _worksheet.Cells["H1"].Value = 1;
            _worksheet.Cells["D4"].Formula = "INDEX(A1:B2,D1:D2,F1:H1)";
            _worksheet.Calculate();
            Assert.AreEqual(1, _worksheet.Cells["D4"].Value);
            Assert.AreEqual(3, _worksheet.Cells["D5"].Value);
            Assert.AreEqual(2, _worksheet.Cells["E4"].Value);
            Assert.AreEqual(4, _worksheet.Cells["E5"].Value);
            Assert.AreEqual(1, _worksheet.Cells["F4"].Value);
            Assert.AreEqual(3, _worksheet.Cells["F5"].Value);
        }

        [TestMethod]
        public void ShouldReturnEntireColumnIfNoRowNo()
        {
            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["B1"].Value = 2;
            _worksheet.Cells["A2"].Value = 3;
            _worksheet.Cells["B2"].Value = 4;
            _worksheet.Cells["A4"].Formula = "INDEX(A1:B2,,1)";
            _worksheet.Calculate();
            Assert.AreEqual(1, _worksheet.Cells["A4"].Value);
            Assert.AreEqual(3, _worksheet.Cells["A5"].Value);
        }

        [TestMethod]
        public void ShouldReturnEntireRowIfNoColNo()
        {
            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["B1"].Value = 2;
            _worksheet.Cells["A2"].Value = 3;
            _worksheet.Cells["B2"].Value = 4;
            _worksheet.Cells["A4"].Formula = "INDEX(A1:B2,1,)";
            _worksheet.Calculate();
            Assert.AreEqual(1, _worksheet.Cells["A4"].Value);
            Assert.AreEqual(2, _worksheet.Cells["B4"].Value);
        }

        private object CalculateIndex(string formula)
        {
            _worksheet.Cells["A1"].Value = 1;
            _worksheet.Cells["B1"].Value = 2;
            _worksheet.Cells["C1"].Value = 3;
            _worksheet.Cells["A2"].Value = 4;
            _worksheet.Cells["B2"].Value = 5;
            _worksheet.Cells["C2"].Value = 6;
            _worksheet.Cells["A3"].Value = 5;
            _worksheet.Cells["B3"].Value = 7;
            _worksheet.Cells["C3"].Value = 9;
            _worksheet.Cells["H10"].Formula = formula;
            _worksheet.Calculate();
            return _worksheet.Cells["H10"].Value;
        }

        [TestMethod]
        [DataRow("INDEX(A1:C2,2,3)", 6)]
        [DataRow("INDEX(A1:C1,2)", 2)]
        [DataRow("INDEX(A1:A2,2)", 4)]
        [DataRow("INDEX(A1:A2,2,0)", 4)]
        [DataRow("INDEX(A1:C1,0,2)", 2)]
        [DataRow("INDEX(A1:C2,1,1,1)", 1)]
        [DataRow("INDEX(A1:C2,1,1,)", 1)]
        [DataRow("INDEX(42,1,1)", 42)]
        [DataRow("INDEX(42,0)", 42)]
        [DataRow("INDEX(A1,0,0)", 1)]
        [DataRow("INDEX(A1:A3,1.5)", 1)]
        [DataRow("SUM(INDEX(A1:C2,0,2))", 7)]
        [DataRow("SUM(INDEX(A1:C2,2,0))", 15)]
        [DataRow("SUM(INDEX(A1:C2,2,))", 15)]
        [DataRow("SUM(INDEX(A1:C2,,2))", 7)]
        [DataRow("SUM(INDEX(A1:C2,0,0))", 21)]
        [DataRow("SUM(INDEX(A1:C2,,))", 21)]
        [DataRow("SUM(INDEX(A1:C2,0,))", 21)]
        [DataRow("SUM(INDEX(A1:C2,,0))", 21)]
        [DataRow("SUM(INDEX(A1:A2,0))", 5)]
        [DataRow("SUM(INDEX(A1:A2,))", 5)]
        [DataRow("SUM(INDEX(A1:C1,0))", 6)]
        [DataRow("SUM(INDEX(A1:C1,))", 6)]
        [DataRow("SUM(INDEX(A1:C1,,0))", 6)]
        [DataRow("SUM(INDEX(A1:C1,G1))", 6)]
        [DataRow("SUM(INDEX(A1:C2,G1,2))", 7)]
        [DataRow("SUM(INDEX({1,2,3;4,5,6},1))", 6)]
        [DataRow("SUM(INDEX({1,2;3,4},2))", 7)]
        [DataRow("SUM(INDEX({1,2;3,4},0,2))", 6)]
        [DataRow("INDEX({1,2;3,4},2,1)", 3)]
        [DataRow("INDEX({1,2,3},2)", 2)]
        [DataRow("SUM(INDEX({1;2;3},0))", 6)]
        [DataRow("SUM(INDEX(A1:C2*2,2))", 30)]
        [DataRow("SUM(A1:INDEX(A1:C2,2,3))", 21)]
        [DataRow("SUM(INDEX(A1:C2,1,2):C2)", 16)]
        [DataRow("ROW(INDEX(A1:C2,2,1))", 2)]
        [DataRow("ROWS(INDEX(A1:C2,0,1))", 2)]
        [DataRow("COLUMN(INDEX(A1:C2,0,3))", 3)]
        [DataRow("SUM(INDEX(A:A,0))", 10)]
        [DataRow("INDEX(A:A,3)", 5)]
        public void ShouldReturnCellRowColumnOrRange(string formula, double expected)
        {
            var result = CalculateIndex(formula);
            Assert.IsNotInstanceOfType(result, typeof(ExcelErrorValue), $"{formula} returned {result}");
            Assert.AreEqual(expected, System.Convert.ToDouble(result), formula);
        }

        [TestMethod]
        [DataRow("INDEX(A1:C2,1)", eErrorType.Ref)]
        [DataRow("INDEX(A1:C2,)", eErrorType.Ref)]
        [DataRow("INDEX(A1:C2,3,1)", eErrorType.Ref)]
        [DataRow("INDEX(A1:C2,1,4)", eErrorType.Ref)]
        [DataRow("SUM(INDEX(A1:C2,3,0))", eErrorType.Ref)]
        [DataRow("SUM(INDEX(A1:C2,3,))", eErrorType.Ref)]
        [DataRow("SUM(INDEX(A1:C2,0,4))", eErrorType.Ref)]
        [DataRow("SUM(INDEX(A1:C2,,4))", eErrorType.Ref)]
        [DataRow("INDEX(A1:C1,2,0)", eErrorType.Ref)]
        [DataRow("INDEX(A1:C1,4)", eErrorType.Ref)]
        [DataRow("INDEX(A1:A2,0,2)", eErrorType.Ref)]
        [DataRow("INDEX({1,2;3,4},3)", eErrorType.Ref)]
        [DataRow("INDEX(42,2)", eErrorType.Ref)]
        [DataRow("INDEX(42,1,2)", eErrorType.Ref)]
        [DataRow("INDEX(A1:C2,1,1,2)", eErrorType.Ref)]
        [DataRow("INDEX({1,2,3},1,0,2)", eErrorType.Ref)]
        [DataRow("SUM(INDEX(A1:C2,1,0,2))", eErrorType.Ref)]
        [DataRow("INDEX(A1:C2,-1,1)", eErrorType.Value)]
        [DataRow("INDEX(A1:C2,1,-1)", eErrorType.Value)]
        [DataRow("INDEX(A1:A2,-2)", eErrorType.Value)]
        [DataRow("INDEX(A1:C1,-1)", eErrorType.Value)]
        [DataRow("INDEX(A1:C2,-1)", eErrorType.Value)]
        [DataRow("INDEX(42,-1,1)", eErrorType.Value)]
        [DataRow("INDEX(42,1,-1)", eErrorType.Value)]
        [DataRow("INDEX(A1:C2,1,1,0)", eErrorType.Value)]
        [DataRow("INDEX(A1:C2,1,1,-1)", eErrorType.Value)]
        [DataRow("INDEX(A1:C2,1/0,1)", eErrorType.Div0)]
        [DataRow("INDEX(A1:C2,1,1/0)", eErrorType.Div0)]
        [DataRow("INDEX(A1:C2,1,1,1/0)", eErrorType.Div0)]
        public void ShouldReturnErrorIfPositionIsInvalid(string formula, eErrorType expected)
        {
            Assert.AreEqual(ExcelErrorValue.Create(expected), CalculateIndex(formula), formula);
        }

        [TestMethod]
        public void ShouldReturnEntireRowOfArrayIfOnlyRowNo()
        {
            Assert.AreEqual(3, CalculateIndex("INDEX({1,2;3,4},2)"));
            Assert.AreEqual(4, _worksheet.Cells["I10"].Value);
        }
    }
}
