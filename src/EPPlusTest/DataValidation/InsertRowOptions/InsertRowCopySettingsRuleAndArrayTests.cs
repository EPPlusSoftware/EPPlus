using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.ConditionalFormatting;
using OfficeOpenXml.ConditionalFormatting.Contracts;
using OfficeOpenXml.DataValidation;
using OfficeOpenXml.DataValidation.Contracts;
using System;
using System.Drawing;
using System.IO;
using System.Linq;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// Tests that data validations, conditional formatting and dynamic array formulas test and use the right cells
    /// after they are copied with ExcelWorksheet.InsertRow(int, int, int, eRowCopySettings).
    /// </summary>
    [TestClass]
    public class InsertRowCopySettingsRuleAndArrayTests
    {
        private static ExcelPackage NewPackage(out ExcelWorksheet ws)
        {
            var p = new ExcelPackage();
            ws = p.Workbook.Worksheets.Add("Sheet1");
            return p;
        }

        private static ExcelPackage SaveAndLoad(ExcelPackage p)
        {
            var ms = new MemoryStream();
            p.SaveAs(ms);
            return new ExcelPackage(ms);
        }

        private static string Rules(ExcelWorksheet ws)
        {
            return string.Join(" | ", ws.ConditionalFormatting.Cast<ExcelConditionalFormattingRule>().Select(x => $"{x.Address.Address}: {x._formula}"));
        }

        private static string Validations(ExcelWorksheet ws)
        {
            return string.Join(" | ", ws.DataValidations.Cast<ExcelDataValidation>().Select(x =>
            {
                ws.DataValidations.GetFormulas(x, out var f1, out var f2);
                return $"{x.Address.Address}: {f1?.ExcelFormula}" + (string.IsNullOrEmpty(f2?.ExcelFormula) ? "" : $"; {f2.ExcelFormula}");
            }));
        }

        /// <summary>
        /// Every cell must be found once in both lookups, and the lookups must agree with the addresses.
        /// </summary>
        private static void AssertLookups(ExcelWorksheet ws)
        {
            foreach (ExcelDataValidation dv in ws.DataValidations)
            {
                foreach (var a in dv.Address.GetAllAddresses())
                {
                    for (var row = a._fromRow; row <= a._toRow; row++)
                    {
                        for (var col = a._fromCol; col <= a._toCol; col++)
                        {
                            Assert.AreSame(dv, ws.DataValidations._validationsRD.GetValuesFromRange(row, col, row, col).Single());
                            Assert.AreSame(dv, ws.DataValidations.GetIntersectingRanges(new ExcelAddress(row, col, row, col)).Single().Value);
                        }
                    }
                }
            }
            Assert.AreEqual(ws.DataValidations.Count, ws.DataValidations.Select(x => x.Uid).Distinct().Count());
        }

        #region Extended rules

        [TestMethod]
        // Source below
        [DataRow("B10", "$A10=1", 3, 2, 10, "B3:B4,B12: $A3=1")]
        [DataRow("B10", "A10>A$1", 3, 2, 10, "B3:B4,B12: A3>A$1")]
        [DataRow("B10", "$A$1=1", 3, 2, 10, "B3:B4,B12: $A$1=1")]
        [DataRow("B10", "$A$10=1", 3, 2, 10, "B3:B4,B12: $A$12=1")]
        [DataRow("B10", "SUM(10:10)>1", 3, 1, 10, "B3,B11: SUM(3:3)>1")]
        [DataRow("B10", "SUM(A:A)>A10", 3, 1, 10, "B3,B11: SUM(A:A)>A3")]
        [DataRow("B10", "Sheet2!A10=1", 3, 2, 10, "B3:B4,B12: Sheet2!A1=1")]
        [DataRow("B10", "Sheet2!$A$10=1", 3, 2, 10, "B3:B4,B12: Sheet2!$A$10=1")]
        // Source above
        [DataRow("B3", "$A3=1", 10, 2, 3, "B3,B10:B11: $A3=1")]
        [DataRow("B3", "B3>B2", 10, 1, 3, "B3,B10: B3>B2")]
        // Source at the insert position. The insert has changed the distance, as in Excel.
        [DataRow("B5", "$A5=1", 5, 1, 5, "B5:B6: $A5=1")]
        [DataRow("B5", "B5>B4", 5, 1, 5, "B5:B6: B5>B3")]
        [DataRow("B5", "B5>B4", 5, 2, 5, "B5:B7: B5>B2")]
        // The reference would leave the worksheet, so the rule is not copied
        [DataRow("B10", "B10>B1", 3, 1, 10, "B11: B11>B1")]
        // Several columns and areas
        [DataRow("B10:D10", "B10>$A10", 3, 1, 10, "B3:D3,B11:D11: B3>$A3")]
        [DataRow("B10,D10", "B10>1", 3, 1, 10, "B3,D3,B11,D11: B3>1")]
        [DataRow("B2,D10", "B2>$A2", 5, 1, 10, "B2,D11,D5: B2>$A2")]
        [DataRow("B20,D10", "B10>1", 3, 1, 10, "D3,D11,B21: B3>1")]
        public void RulesTestTheirOwnRow(string address, string formula, int rowFrom, int rows, int copyFrom, string expected)
        {
            using (var p = NewPackage(out var ws))
            {
                p.Workbook.Worksheets.Add("Sheet2");
                ws.ConditionalFormatting.AddExpression(new ExcelAddress(address)).Formula = formula;
                ws.DataValidations.AddCustomValidation(address.Replace(",", " ")).Formula.ExcelFormula = formula;

                ws.InsertRow(rowFrom, rows, copyFrom, eRowCopySettings.ConditionalFormatting | eRowCopySettings.DataValidations);

                Assert.AreEqual(expected, Rules(ws), "Conditional formatting");
                Assert.AreEqual(expected, Validations(ws), "Data validation");
                AssertLookups(ws);
            }
        }

        [TestMethod]
        public void AreasStayMergedInALoop()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.ConditionalFormatting.AddExpression(new ExcelAddress("B3")).Formula = "$A3=1";
                ws.DataValidations.AddCustomValidation("B3").Formula.ExcelFormula = "$A3=1";

                for (var row = 3; row < 9; row++)
                {
                    ws.InsertRow(row, 1, row, eRowCopySettings.All);
                }

                Assert.AreEqual("B3:B9: $A3=1", Rules(ws));
                Assert.AreEqual("B3:B9: $A3=1", Validations(ws));
                AssertLookups(ws);
            }
        }

        #endregion

        #region Conditional formatting

        [TestMethod]
        public void BothFormulasOfBetweenAreMoved()
        {
            using (var p = NewPackage(out var ws))
            {
                var cf = (ExcelConditionalFormattingRule)ws.ConditionalFormatting.AddBetween(new ExcelAddress("C10"));
                cf.Formula = "$A10";
                cf.Formula2 = "$B10";

                ws.InsertRow(3, 1, 10, eRowCopySettings.ConditionalFormatting);

                Assert.AreEqual("C3,C11", cf.Address.Address);
                Assert.AreEqual("$A3", cf.Formula);
                Assert.AreEqual("$B3", cf.Formula2);
            }
        }

        [TestMethod]
        public void FormulaIsReadFromTheRightCellAfterTheRuleHasBeenEvaluated()
        {
            using (var p = NewPackage(out var ws))
            {
                var cf = (ExcelConditionalFormattingRule)ws.ConditionalFormatting.AddExpression(new ExcelAddress("B10:B11"));
                cf.Formula = "$A10=1";
                Assert.AreEqual("$A11=1", cf.GetCellFormula(new ExcelAddress("B11")));     // Caches the tokens

                ws.InsertRow(3, 2, 10, eRowCopySettings.ConditionalFormatting);

                foreach (var row in new[] { 3, 4, 12, 13 })
                {
                    Assert.AreEqual($"$A{row}=1", cf.GetCellFormula(new ExcelAddress($"B{row}")));
                }
            }
        }

        [TestMethod]
        public void RulesWithBuiltInFormulasUseTheNewTopLeftCell()
        {
            using (var p = NewPackage(out var ws))
            {
                var address = new ExcelAddress("B10");
                ws.ConditionalFormatting.AddContainsText(address).Text = "B10";
                ws.ConditionalFormatting.AddBeginsWith(address).Text = "x";
                ws.ConditionalFormatting.AddEndsWith(address).Text = "x";
                ws.ConditionalFormatting.AddNotContainsText(address).Text = "x";
                ws.ConditionalFormatting.AddContainsBlanks(address);
                ws.ConditionalFormatting.AddNotContainsBlanks(address);
                ws.ConditionalFormatting.AddContainsErrors(address);
                ws.ConditionalFormatting.AddNotContainsErrors(address);
                ws.ConditionalFormatting.AddYesterday(address);
                ws.ConditionalFormatting.AddThisMonth(address);

                ws.InsertRow(3, 2, 10, eRowCopySettings.ConditionalFormatting);

                Assert.AreEqual(10, ws.ConditionalFormatting.Count);
                foreach (ExcelConditionalFormattingRule cf in ws.ConditionalFormatting)
                {
                    Assert.AreEqual("B3:B4,B12", cf.Address.Address, cf.Type.ToString());
                    StringAssert.Contains(cf._formula, "B3", cf.Type.ToString());
                    Assert.IsFalse(cf._formula.Contains("B12"), $"{cf.Type}: {cf._formula}");
                }
                Assert.AreEqual("NOT(ISERROR(SEARCH(\"B10\",B3)))", ((ExcelConditionalFormattingRule)ws.ConditionalFormatting[0])._formula);
                Assert.AreEqual("B10", ((IExcelConditionalFormattingContainsText)ws.ConditionalFormatting[0]).Text);
            }
        }

        /// <summary>
        /// A plain insert moved the reference in these rules twice, once with the address and once with the formula.
        /// </summary>
        [TestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public void RulesWithBuiltInFormulasAreMovedOnce(bool isLoaded)
        {
            using (var p = NewPackage(out var newWs))
            {
                newWs.ConditionalFormatting.AddContainsBlanks(new ExcelAddress("B10"));
                newWs.ConditionalFormatting.AddNotContainsErrors(new ExcelAddress("B10"));
                newWs.ConditionalFormatting.AddBeginsWith(new ExcelAddress("C10")).Formula = "$A10";
                using (var p2 = SaveAndLoad(p))
                {
                    var ws = isLoaded ? p2.Workbook.Worksheets[0] : newWs;

                    ws.InsertRow(5, 2);
                    Assert.AreEqual("B12: LEN(TRIM(B12))=0 | B12: NOT(ISERROR(B12)) | C12: LEFT(C12,LEN($A12))=$A12", Rules(ws));

                    ws.InsertColumn(1, 1);
                    Assert.AreEqual("C12: LEN(TRIM(C12))=0 | C12: NOT(ISERROR(C12)) | D12: LEFT(D12,LEN($B12))=$B12", Rules(ws));

                    ws.DeleteRow(5, 2);
                    Assert.AreEqual("C10: LEN(TRIM(C10))=0 | C10: NOT(ISERROR(C10)) | D10: LEFT(D10,LEN($B10))=$B10", Rules(ws));
                }
            }
        }

        [TestMethod]
        public void TextRuleReferringToTheRowAboveIsExtended()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.ConditionalFormatting.AddBeginsWith(new ExcelAddress("C10")).Formula = "C9";

                ws.InsertRow(10, 1, 10, eRowCopySettings.ConditionalFormatting);

                Assert.AreEqual("C10:C11: LEFT(C10,LEN(C8))=C8", Rules(ws));
            }
        }

        [TestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public void NotContainsTextRuleReferringToTheRowAboveIsExtended(bool isLoaded)
        {
            using (var p = NewPackage(out var newWs))
            {
                newWs.ConditionalFormatting.AddNotContainsText(new ExcelAddress("C10")).Formula = "C9";
                using (var p2 = SaveAndLoad(p))
                {
                    var ws = isLoaded ? p2.Workbook.Worksheets[0] : newWs;

                    ws.InsertRow(10, 1, 10, eRowCopySettings.ConditionalFormatting);

                    Assert.AreEqual("C10:C11: ISERROR(SEARCH(C8,C10))", Rules(ws));
                }
            }
        }

        [TestMethod]
        public void RulesComparingAllTheirCellsAreExtended()
        {
            using (var p = NewPackage(out var ws))
            {
                var address = new ExcelAddress("B10:B12");
                ws.ConditionalFormatting.AddTwoColorScale(address);
                ws.ConditionalFormatting.AddThreeColorScale(address);
                ws.ConditionalFormatting.AddDatabar(address, Color.Red);
                ws.ConditionalFormatting.AddThreeIconSet(address, eExcelconditionalFormatting3IconsSetType.Arrows);
                ws.ConditionalFormatting.AddTop(address);
                ws.ConditionalFormatting.AddAboveAverage(address);
                ws.ConditionalFormatting.AddDuplicateValues(address);

                ws.InsertRow(3, 1, 11, eRowCopySettings.ConditionalFormatting);

                Assert.AreEqual(7, ws.ConditionalFormatting.Count);
                Assert.IsTrue(ws.ConditionalFormatting.All(x => x.Address.Address == "B11:B13,B3"));
            }
        }

        #endregion

        #region Data validation

        [TestMethod]
        public void ValidationsOfAllTypesMoveTheirFormulas()
        {
            using (var p = NewPackage(out var ws))
            {
                var i = ws.DataValidations.AddIntegerValidation("A5"); i.Formula.ExcelFormula = "A4"; i.Formula2.ExcelFormula = "A5+9"; i.Operator = ExcelDataValidationOperator.between;
                var d = ws.DataValidations.AddDecimalValidation("B5"); d.Formula.Value = 1.5; d.Formula2.ExcelFormula = "B4"; d.Operator = ExcelDataValidationOperator.between;
                var dt = ws.DataValidations.AddDateTimeValidation("C5"); dt.Formula.Value = new DateTime(2026, 1, 1); dt.Formula2.ExcelFormula = "C4"; dt.Operator = ExcelDataValidationOperator.between;
                var t = ws.DataValidations.AddTimeValidation("D5"); t.Formula.ExcelFormula = "D4"; t.Formula2.ExcelFormula = "D3"; t.Operator = ExcelDataValidationOperator.between;
                var l = ws.DataValidations.AddListValidation("E5"); l.Formula.ExcelFormula = "E3:E4";
                var len = ws.DataValidations.AddTextLengthValidation("F5"); len.Formula.ExcelFormula = "F4"; len.Operator = ExcelDataValidationOperator.lessThan;

                ws.InsertRow(5, 1, 5, eRowCopySettings.DataValidations);

                Assert.AreEqual(6, ws.DataValidations.Count);
                AssertLookups(ws);
                Assert.AreEqual("A5:A6: A3; A5+9 | B5:B6: ; B3 | C5:C6: ; C3 | D5:D6: D3; D2 | E5:E6: E2:E3 | F5:F6: F3", Validations(ws));
                Assert.AreEqual(1.5, d.Formula.Value);
                Assert.AreEqual(new DateTime(2026, 1, 1), dt.Formula.Value);
            }
        }

        [TestMethod]
        public void OccupiedColumnsAreLeftWhenTheValidationIsMovedUp()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.DataValidations.AddCustomValidation("A1:A6").Formula.ExcelFormula = "A1>0";
                ws.DataValidations.AddCustomValidation("A10:C10").Formula.ExcelFormula = "A10>$D10";

                ws.InsertRow(3, 1, 10, eRowCopySettings.DataValidations);

                Assert.AreEqual("A1:A7: A1>0 | B3:C3,A11:C11: A3>$D3", Validations(ws));
                AssertLookups(ws);
            }
        }

        [TestMethod]
        public void ListOfValuesIsStillExtended()
        {
            using (var p = NewPackage(out var ws))
            {
                var dv = ws.DataValidations.AddListValidation("A10");
                dv.Formula.Values.Add("x");
                dv.Formula.Values.Add("y");

                ws.InsertRow(3, 1, 10, eRowCopySettings.DataValidations);

                Assert.AreEqual("A11,A3", dv.Address.Address);
                CollectionAssert.AreEqual(new[] { "x", "y" }, dv.Formula.Values.ToArray());
            }
        }

        #endregion

        #region Dynamic arrays

        [TestMethod]
        public void DynamicArraysAreCopiedAndCalculated()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["A3"].Value = 1;
                ws.Cells["B3"].Value = 4;
                ws.Cells["D3"].Formula = "SUM(A3:B3*2)";
                ws.Cells["F3"].Formula = "A3:B3*2";     // Spills to G3
                ws.Calculate();

                ws.InsertRow(6, 2, 3, eRowCopySettings.Formulas);
                Assert.AreEqual("SUM(A6:B6*2)", ws.Cells["D6"].Formula);
                Assert.AreEqual("A7:B7*2", ws.Cells["F7"].Formula);
                Assert.AreEqual("", ws.Cells["G7"].Formula);

                ws.Cells["A6"].Value = 10;
                ws.Cells["B6"].Value = 20;
                ws.Calculate();

                Assert.AreEqual(60d, Convert.ToDouble(ws.Cells["D6"].Value));
                Assert.AreEqual(20d, Convert.ToDouble(ws.Cells["F6"].Value));
                Assert.AreEqual(40d, Convert.ToDouble(ws.Cells["G6"].Value));
                Assert.AreEqual(10d, Convert.ToDouble(ws.Cells["D3"].Value));
            }
        }

        [TestMethod]
        public void OnlyTheFirstRowOfADynamicArraySpillingDownIsCopied()
        {
            using (var p = NewPackage(out var ws))
            {
                for (var row = 3; row < 6; row++) ws.Cells[row, 1].Value = row;
                ws.Cells["D3"].Formula = "A3:A5*2";
                ws.Calculate();
                Assert.AreEqual(10d, Convert.ToDouble(ws.Cells["D5"].Value));

                ws.InsertRow(20, 1, 4, eRowCopySettings.Formulas);
                Assert.AreEqual("", ws.Cells["D20"].Formula);

                ws.InsertRow(30, 1, 3, eRowCopySettings.Formulas);
                Assert.AreEqual("A30:A32*2", ws.Cells["D30"].Formula);
                ws.Cells["A32"].Value = 50;
                ws.Calculate();
                Assert.AreEqual(100d, Convert.ToDouble(ws.Cells["D32"].Value));
            }
        }

        [TestMethod]
        public void DynamicArrayIsCopiedInALoadedWorkbookAndStaysDynamicWhenSaved()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["A3"].Value = 1;
                ws.Cells["B3"].Value = 4;
                ws.Cells["D3"].Formula = "SUM(A3:B3*2)";
                ws.Calculate();

                using (var p2 = SaveAndLoad(p))
                {
                    p2.Workbook.Worksheets[0].InsertRow(3, 1, 3, eRowCopySettings.Formulas);
                    using (var p3 = SaveAndLoad(p2))
                    {
                        var ws3 = p3.Workbook.Worksheets[0];
                        Assert.AreEqual("SUM(A3:B3*2)", ws3.Cells["D3"].Formula);
                        Assert.AreEqual("SUM(A4:B4*2)", ws3.Cells["D4"].Formula);
                        Assert.IsTrue(p3.Workbook.Metadata.IsFormulaDynamic(ws3._metadataStore.GetValue(3, 4).cm));
                        Assert.IsTrue(p3.Workbook.Metadata.IsFormulaDynamic(ws3._metadataStore.GetValue(4, 4).cm));
                    }
                }
            }
        }

        [TestMethod]
        public void LegacyArrayIsNotCopiedEvenAfterCalculate()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["A3"].Value = 1;
                ws.Cells["D3"].CreateArrayFormula("SUM(A3:B3*2)");
                ws.Calculate();

                ws.InsertRow(6, 1, 3, eRowCopySettings.Formulas);

                Assert.AreEqual("", ws.Cells["D6"].Formula);
            }
        }

        #endregion
    }
}
