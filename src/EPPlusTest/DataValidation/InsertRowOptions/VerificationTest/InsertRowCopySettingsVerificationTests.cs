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
    /// Edge cases for ExcelWorksheet.InsertRow(int, int, int, eRowCopySettings) not covered by InsertRowCopySettingsTests.
    /// Every test asserts the expected behaviour, so a failing test demonstrates a bug.
    /// </summary>
    [TestClass]
    public class InsertRowCopySettingsVerificationTests
    {
        private static ExcelPackage NewPackage(out ExcelWorksheet ws)
        {
            var p = new ExcelPackage();
            ws = p.Workbook.Worksheets.Add("Sheet1");
            return p;
        }

        private static void AssertNoOverlappingValidations(ExcelWorksheet ws)
        {
            var parts = ws.DataValidations
                .SelectMany((dv, ix) => dv.Address.GetAllAddresses().Select(a => new { ix, a }))
                .ToList();
            foreach (var x in parts)
            {
                foreach (var y in parts.Where(y => y.ix > x.ix))
                {
                    Assert.AreEqual(ExcelAddressBase.eAddressCollision.No, x.a.Collide(y.a),
                        $"Data validations overlap: {x.a.Address} and {y.a.Address}");
                }
            }
        }

        #region Formulas

        /// <summary>
        /// Copying the row at the insert position: C3 (=C2+B3) is copied to the new rows 3 and 4.
        /// The references are read after the shift, when C5 is =C2+B5, so C2 has become "three rows up".
        /// </summary>
        [TestMethod]
        public void RunningBalanceCopiedFromRowAtInsertPosition()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["C3"].Formula = "C2+B3";

                ws.InsertRow(3, 2, 3, eRowCopySettings.Formulas);

                Assert.AreEqual("C2+B3", ws.Cells["C3"].Formula);
                Assert.AreEqual("C3+B4", ws.Cells["C4"].Formula);
            }
        }

        /// <summary>
        /// Same cause, source above: B5 refers to the next row, which is shifted by the insert.
        /// </summary>
        [TestMethod]
        public void FormulaReferringToNextRowCopiedFromRowAbove()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["B5"].Formula = "A6-A5";

                ws.InsertRow(6, 1, 5, eRowCopySettings.Formulas);

                Assert.AreEqual("A7-A6", ws.Cells["B6"].Formula);
            }
        }

        /// <summary>
        /// Predates the patch: a plain InsertRow(6, 1) already damages the source formula itself (UpdateFormulaReferences).
        /// The copy spreads the damaged formula to the new rows.
        /// </summary>
        [TestMethod]
        public void ExpandingRangeStartingOnSourceRowKeepsBothEnds()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["C3"].Formula = "SUM(B$3:B3)";

                ws.InsertRow(4, 1, 3, eRowCopySettings.Formulas);

                Assert.AreEqual("SUM(B$3:B4)", ws.Cells["C4"].Formula);
            }
        }

        /// <summary>
        /// Predates the patch: a plain InsertRow(6, 1) already damages the source formula itself (UpdateFormulaReferences).
        /// The copy spreads the damaged formula to the new rows.
        /// </summary>
        [TestMethod]
        public void RangeOperatorBeforeFunctionIsCopied()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["E3"].Formula = "SUM(A3:INDEX(A3:C3,2))";

                ws.InsertRow(6, 1, 3, eRowCopySettings.Formulas);

                Assert.AreEqual("SUM(A6:INDEX(A6:C6,2))", ws.Cells["E6"].Formula);
            }
        }

        /// <summary>
        /// Predates the patch: a plain InsertRow(6, 1) already damages the source formula itself (UpdateFormulaReferences).
        /// The copy spreads the damaged formula to the new rows.
        /// </summary>
        [TestMethod]
        public void RangeOperatorAfterFunctionIsCopied()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["E3"].Formula = "SUM(OFFSET(A3,0,0):B3)";

                ws.InsertRow(6, 1, 3, eRowCopySettings.Formulas);

                Assert.AreEqual("SUM(OFFSET(A6,0,0):B6)", ws.Cells["E6"].Formula);
            }
        }

        /// <summary>
        /// The source formula is intact; the R1C1 round trip in CopyFormulasFromRow breaks it. Cells.Copy handles it correctly.
        /// </summary>
        [TestMethod]
        public void IntersectionOperatorIsCopied()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["E3"].Formula = "SUM(A3:C3 B3:D3)";

                ws.InsertRow(6, 1, 3, eRowCopySettings.Formulas);

                Assert.AreEqual("SUM(A6:C6 B6:D6)", ws.Cells["E6"].Formula);
            }
        }

        #endregion

        #region Data validations

        /// <summary>
        /// A2:A4 ends directly above the new rows and is extended to A2:A6 by the insert, but _validationsRD is not.
        /// The copy then believes A5:A6 is free and puts a second validation there.
        /// </summary>
        [TestMethod]
        public void DataValidationIsNotCopiedOverValidationEndingDirectlyAbove()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.DataValidations.AddListValidation("A2:A4").Formula.Values.Add("x");
                ws.DataValidations.AddListValidation("A10").Formula.Values.Add("y");

                ws.InsertRow(5, 2, 10, eRowCopySettings.DataValidations);

                AssertNoOverlappingValidations(ws);
            }
        }

        /// <summary>
        /// RangeDictionary.InsertRow shifts row numbers by 20 bits as int, which overflows past row 2048. The overflow predates
        /// the patch, but the copy relies on the lookup and silently skips the validation.
        /// </summary>
        [TestMethod]
        public void DataValidationIsCopiedFromBelowPastRow2048()
        {
            using (var p = NewPackage(out var ws))
            {
                var dv = ws.DataValidations.AddListValidation("A3000");
                dv.Formula.Values.Add("x");

                ws.InsertRow(2990, 1, 3000, eRowCopySettings.DataValidations);

                Assert.AreEqual("A3001,A2990", dv.Address.Address);
            }
        }

        /// <summary>
        /// An unrelated validation (A2500:A3000) ending above the insert is shifted in _validationsRD, so the new rows look occupied.
        /// </summary>
        [TestMethod]
        public void DataValidationIsCopiedFromAbovePastRow2048()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.DataValidations.AddListValidation("A1:A10").Formula.Values.Add("x");
                ws.DataValidations.AddListValidation("A2500:A3000").Formula.Values.Add("y");
                var dv = ws.DataValidations.AddListValidation("A20");
                dv.Formula.Values.Add("z");

                ws.InsertRow(3002, 2, 20, eRowCopySettings.DataValidations);

                Assert.AreEqual("A20,A3002:A3003", dv.Address.Address);
            }
        }

        #endregion

        #region Charts

        [TestMethod]
        public void SeriesInSecondChartTypeOfComboChartIsExtended()
        {
            using (var p = NewPackage(out var ws))
            {
                var line = ws.Drawings.AddLineChart("chart", eLineChartType.Line);
                var s1 = line.Series.Add("B2:B5", "A2:A5");
                var bar = line.PlotArea.ChartTypes.AddBarChart(eBarChartType.ColumnClustered);
                var s2 = bar.Series.Add("C2:C5", "A2:A5");

                ws.InsertRow(6, 2, 5, eRowCopySettings.ChartSeries);

                Assert.AreEqual("Sheet1!B2:B7", s1.Series);
                Assert.AreEqual("Sheet1!C2:C7", s2.Series);
            }
        }

        [TestMethod]
        public void BubbleSizeIsExtendedWithTheSeries()
        {
            using (var p = NewPackage(out var ws))
            {
                var chart = ws.Drawings.AddBubbleChart("chart", eBubbleChartType.Bubble);
                var serie = (ExcelBubbleChartSerie)chart.Series.Add("B2:B5", "A2:A5", "C2:C5");

                ws.InsertRow(6, 2, 5, eRowCopySettings.ChartSeries);

                Assert.AreEqual("Sheet1!B2:B7", serie.Series);
                Assert.AreEqual("Sheet1!C2:C7", serie.BubbleSize);
            }
        }

        [TestMethod]
        public void SeriesInGroupedChartIsExtended()
        {
            using (var p = NewPackage(out var ws))
            {
                var chart = ws.Drawings.AddLineChart("chart", eLineChartType.Line);
                var serie = chart.Series.Add("B2:B5", "A2:A5");
                chart.Group(ws.Drawings.AddShape("shape", OfficeOpenXml.Drawing.eShapeStyle.Rect));

                ws.InsertRow(6, 2, 5, eRowCopySettings.ChartSeries);

                Assert.AreEqual("Sheet1!B2:B7", serie.Series);
            }
        }

        [TestMethod]
        public void SeriesInChartOnAnotherWorksheetIsExtended()
        {
            using (var p = NewPackage(out var ws))
            {
                var dashboard = p.Workbook.Worksheets.Add("Dashboard");
                var chart = dashboard.Drawings.AddLineChart("chart", eLineChartType.Line);
                var serie = chart.Series.Add("Sheet1!B2:B5", "Sheet1!A2:A5");

                ws.InsertRow(6, 2, 5, eRowCopySettings.ChartSeries);

                Assert.AreEqual("Sheet1!B2:B7", serie.Series);
            }
        }

        #endregion

        #region Other

        [TestMethod]
        public void FilterDatabaseNameIsExtendedWithAutoFilter()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["A1:C5"].AutoFilter = true;

                ws.InsertRow(6, 2, 5, eRowCopySettings.AutoFilter);

                Assert.AreEqual("A1:C7", ws.AutoFilter.Address.Address);
                Assert.AreEqual("$A$1:$C$7", ws.Names["_xlnm._FilterDatabase"].Address);
            }
        }

        /// <summary>
        /// Before the patch the three argument overload ignored values below 1.
        /// </summary>
        [TestMethod]
        public void OldOverloadStillIgnoresNegativeCopyStylesFromRow()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["A3"].Value = "x";

                ws.InsertRow(3, 1, -1);

                Assert.AreEqual("x", ws.Cells["A4"].Value);
            }
        }

        #endregion
    }
}
