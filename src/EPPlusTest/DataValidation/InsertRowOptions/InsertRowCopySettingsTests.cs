using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Sparkline;
using System;
using System.IO;
using System.Linq;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// Tests for ExcelWorksheet.InsertRow(int rowFrom, int rows, int copyFromRow, eRowCopySettings copySettings).
    /// </summary>
    [TestClass]
    public class InsertRowCopySettingsTests
    {
        private static ExcelPackage NewPackage(out ExcelWorksheet ws)
        {
            var p = new ExcelPackage();
            ws = p.Workbook.Worksheets.Add("Sheet1");
            return p;
        }

        private static string DvAddress(ExcelWorksheet ws, int index = 0)
        {
            return ws.DataValidations[index].Address.Address;
        }

        private static bool HasDv(ExcelWorksheet ws, string cell)
        {
            var c = new ExcelCellAddress(cell);
            return ws.DataValidations._validationsRD.Exists(c.Row, c.Column);
        }

        #region Styles

        [TestMethod]
        public void OldOverloadCopiesStylesButNotDataValidations()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["A3"].Style.Font.Bold = true;
                ws.DataValidations.AddListValidation("A3").Formula.Values.Add("x");

                ws.InsertRow(6, 2, 3);

                Assert.IsTrue(ws.Cells["A6"].Style.Font.Bold);
                Assert.IsTrue(ws.Cells["A7"].Style.Font.Bold);
                Assert.AreEqual("A3", DvAddress(ws));
            }
        }

        [TestMethod]
        public void StylesOnlyMatchesOldOverload()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["A3"].Style.Font.Bold = true;
                ws.Cells["B3"].Formula = "A3*2";
                ws.DataValidations.AddListValidation("A3").Formula.Values.Add("x");

                ws.InsertRow(6, 2, 3, eRowCopySettings.Styles);

                Assert.IsTrue(ws.Cells["A6"].Style.Font.Bold);
                Assert.AreEqual("A3", DvAddress(ws));
                Assert.AreEqual("", ws.Cells["B6"].Formula);
            }
        }

        [TestMethod]
        public void WithoutStylesFlagStylesAreNotCopied()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["A3"].Style.Font.Bold = true;
                ws.DataValidations.AddListValidation("A3").Formula.Values.Add("x");

                ws.InsertRow(6, 1, 3, eRowCopySettings.DataValidations);

                Assert.IsFalse(ws.Cells["A6"].Style.Font.Bold);
                Assert.AreEqual("A3,A6", DvAddress(ws));
            }
        }

        [TestMethod]
        public void CopyFromRowZeroCopiesNothing()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["A3"].Style.Font.Bold = true;
                ws.DataValidations.AddListValidation("A3").Formula.Values.Add("x");

                ws.InsertRow(6, 1, 0, eRowCopySettings.All);

                Assert.IsFalse(ws.Cells["A6"].Style.Font.Bold);
                Assert.AreEqual("A3", DvAddress(ws));
            }
        }

        [TestMethod]
        public void NegativeCopyFromRowThrows()
        {
            using (var p = NewPackage(out var ws))
            {
                Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => ws.InsertRow(6, 1, -1, eRowCopySettings.All));
            }
        }

        #endregion

        #region Data validations

        [TestMethod]
        public void DataValidationIsExtendedToNewRows()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.DataValidations.AddListValidation("A3:C3").Formula.Values.Add("x");

                ws.InsertRow(6, 2, 3, eRowCopySettings.DataValidations);

                Assert.AreEqual("A3:C3,A6:C7", DvAddress(ws));
                Assert.IsTrue(HasDv(ws, "B7"));
                Assert.IsFalse(HasDv(ws, "B5"));
            }
        }

        [TestMethod]
        public void DataValidationDirectlyAboveIsMerged()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.DataValidations.AddListValidation("A2:A4").Formula.Values.Add("x");

                ws.InsertRow(5, 2, 4, eRowCopySettings.DataValidations);

                Assert.AreEqual("A2:A6", DvAddress(ws));
            }
        }

        [TestMethod]
        public void DataValidationFromRowBelowInsertUsesShiftedRow()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.DataValidations.AddListValidation("B10").Formula.Values.Add("x");

                // Row 10 is moved to row 12 by the insert; the new rows are 3 and 4.
                ws.InsertRow(3, 2, 10, eRowCopySettings.DataValidations);

                Assert.AreEqual("B12,B3:B4", DvAddress(ws));
                Assert.IsTrue(HasDv(ws, "B3"));
            }
        }

        [TestMethod]
        public void DataValidationIsNotCopiedOverAnotherValidation()
        {
            using (var p = NewPackage(out var ws))
            {
                var dvBig = ws.DataValidations.AddListValidation("A1:A20");
                dvBig.Formula.Values.Add("big");
                var dvSource = ws.DataValidations.AddListValidation("A25:B25");
                dvSource.Formula.Values.Add("src");

                // A1:A20 grows to A1:A22 and covers A5:A6, so only column B gets the copied validation.
                ws.InsertRow(5, 2, 25, eRowCopySettings.DataValidations);

                Assert.AreEqual("A1:A22", dvBig.Address.Address);
                Assert.AreEqual("A27:B27,B5:B6", dvSource.Address.Address);
            }
        }

        [TestMethod]
        public void DataValidationSurvivesSaveAndLoad()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.DataValidations.AddListValidation("A3").Formula.Values.Add("x");
                ws.InsertRow(6, 2, 3, eRowCopySettings.DataValidations);

                using (var ms = new MemoryStream())
                {
                    p.SaveAs(ms);
                    using (var p2 = new ExcelPackage(ms))
                    {
                        var ws2 = p2.Workbook.Worksheets[0];
                        Assert.AreEqual(1, ws2.DataValidations.Count);
                        Assert.IsTrue(HasDv(ws2, "A7"));
                    }
                }
            }
        }

        #endregion

        #region Conditional formatting

        [TestMethod]
        public void ConditionalFormattingIsExtendedToNewRows()
        {
            using (var p = NewPackage(out var ws))
            {
                var cf = ws.ConditionalFormatting.AddGreaterThan(new ExcelAddress("C3:E3"));
                cf.Formula = "1";

                ws.InsertRow(6, 2, 3, eRowCopySettings.ConditionalFormatting);

                Assert.AreEqual("C3:E3,C6:E7", cf.Address.Address);
            }
        }

        [TestMethod]
        public void ConditionalFormattingNotCopiedWithoutFlag()
        {
            using (var p = NewPackage(out var ws))
            {
                var cf = ws.ConditionalFormatting.AddGreaterThan(new ExcelAddress("C3:E3"));
                cf.Formula = "1";

                ws.InsertRow(6, 2, 3, eRowCopySettings.Styles | eRowCopySettings.DataValidations);

                Assert.AreEqual("C3:E3", cf.Address.Address);
            }
        }

        #endregion

        #region Formulas

        [TestMethod]
        public void FormulasAreCopiedWithRelativeReferencesAdjusted()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["B3"].Formula = "A3*2";
                ws.Cells["C3"].Formula = "$A$1+A3";

                ws.InsertRow(6, 2, 3, eRowCopySettings.Formulas);

                Assert.AreEqual("A6*2", ws.Cells["B6"].Formula);
                Assert.AreEqual("A7*2", ws.Cells["B7"].Formula);
                Assert.AreEqual("$A$1+A6", ws.Cells["C6"].Formula);
                Assert.AreEqual("A3*2", ws.Cells["B3"].Formula);
            }
        }

        [TestMethod]
        public void SharedFormulaInSourceRowIsCopied()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["B3:D3"].Formula = "A3+1";

                ws.InsertRow(6, 1, 3, eRowCopySettings.Formulas);

                Assert.AreEqual("A6+1", ws.Cells["B6"].Formula);
                Assert.AreEqual("C6+1", ws.Cells["D6"].Formula);
            }
        }

        [TestMethod]
        public void CopiedFormulasCalculate()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["B3"].Formula = "A3*2";

                ws.InsertRow(4, 1, 3, eRowCopySettings.Formulas);
                ws.Cells["A4"].Value = 21;
                ws.Calculate();

                Assert.AreEqual(42d, Convert.ToDouble(ws.Cells["B4"].Value));
            }
        }

        [TestMethod]
        public void ArrayFormulasAreNotCopied()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["B3"].CreateArrayFormula("SUM(A3:A3)");

                ws.InsertRow(6, 1, 3, eRowCopySettings.Formulas);

                Assert.AreEqual("", ws.Cells["B6"].Formula);
            }
        }

        #endregion

        #region Auto filter

        [TestMethod]
        public void AutoFilterIsExtendedWhenAppendingBelowIt()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["A1:C5"].AutoFilter = true;

                ws.InsertRow(6, 2, 5, eRowCopySettings.AutoFilter);

                Assert.AreEqual("A1:C7", ws.AutoFilter.Address.Address);
            }
        }

        [TestMethod]
        public void AutoFilterIsNotExtendedWithoutFlag()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["A1:C5"].AutoFilter = true;

                ws.InsertRow(6, 2, 5, eRowCopySettings.Styles);

                Assert.AreEqual("A1:C5", ws.AutoFilter.Address.Address);
            }
        }

        #endregion

        #region Sparklines

        [TestMethod]
        public void SparklineInSourceRowIsCopied()
        {
            using (var p = NewPackage(out var ws))
            {
                var slg = ws.SparklineGroups.Add(eSparklineType.Line, ws.Cells["D3"], ws.Cells["A3:C3"]);

                ws.InsertRow(6, 2, 3, eRowCopySettings.Sparklines);

                Assert.AreEqual(3, slg.Sparklines.Count);
                var sl6 = slg.Sparklines.Single(x => x.Cell.Row == 6);
                Assert.AreEqual(4, sl6.Cell.Column);
                Assert.AreEqual("A6:C6", sl6.RangeAddress.LocalAddress);
                var sl7 = slg.Sparklines.Single(x => x.Cell.Row == 7);
                Assert.AreEqual("A7:C7", sl7.RangeAddress.LocalAddress);
            }
        }

        [TestMethod]
        public void SparklineIsNotCopiedWithoutFlag()
        {
            using (var p = NewPackage(out var ws))
            {
                var slg = ws.SparklineGroups.Add(eSparklineType.Line, ws.Cells["D3"], ws.Cells["A3:C3"]);

                ws.InsertRow(6, 2, 3, eRowCopySettings.Styles);

                Assert.AreEqual(1, slg.Sparklines.Count);
            }
        }

        #endregion

        #region Chart series

        [TestMethod]
        public void ChartSerieIsExtendedWhenAppendingBelowIt()
        {
            using (var p = NewPackage(out var ws))
            {
                var chart = ws.Drawings.AddLineChart("chart", eLineChartType.Line);
                var serie = chart.Series.Add("B2:B5", "A2:A5");

                ws.InsertRow(6, 2, 5, eRowCopySettings.ChartSeries);

                var y = new ExcelAddressBase(serie.Series);
                var x = new ExcelAddressBase(serie.XSeries);
                Assert.AreEqual(2, y._fromRow);
                Assert.AreEqual(7, y._toRow);
                Assert.AreEqual(7, x._toRow);
            }
        }

        [TestMethod]
        public void ChartSerieIsNotExtendedWithoutFlag()
        {
            using (var p = NewPackage(out var ws))
            {
                var chart = ws.Drawings.AddLineChart("chart", eLineChartType.Line);
                var serie = chart.Series.Add("B2:B5", "A2:A5");

                ws.InsertRow(6, 2, 5, eRowCopySettings.Styles);

                Assert.AreEqual(5, new ExcelAddressBase(serie.Series)._toRow);
            }
        }

        #endregion

        #region All

        [TestMethod]
        public void AllCopiesEverything()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["A1:C1"].Value = new object[] { "H1", "H2", "H3" };
                ws.Cells["A1:C3"].AutoFilter = true;
                ws.Cells["A3"].Style.Font.Bold = true;
                ws.Cells["B3"].Formula = "A3*2";
                ws.DataValidations.AddIntegerValidation("A3").Formula.Value = 1;
                var cf = ws.ConditionalFormatting.AddGreaterThan(new ExcelAddress("B3"));
                cf.Formula = "1";
                var slg = ws.SparklineGroups.Add(eSparklineType.Line, ws.Cells["D3"], ws.Cells["A3:C3"]);

                ws.InsertRow(4, 1, 3, eRowCopySettings.All);

                Assert.IsTrue(ws.Cells["A4"].Style.Font.Bold);
                Assert.AreEqual("A4*2", ws.Cells["B4"].Formula);
                Assert.AreEqual("A3:A4", DvAddress(ws));
                Assert.AreEqual("B3:B4", cf.Address.Address);
                Assert.AreEqual("A1:C4", ws.AutoFilter.Address.Address);
                Assert.AreEqual(2, slg.Sparklines.Count);
            }
        }

        #endregion
    }
}
