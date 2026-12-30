using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Sparkline;
using System.Linq;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    /// <summary>
    /// Pitfalls in ExcelWorksheet.InsertRow(int, int, int, eRowCopySettings) found after the fixes in VerificationTest.
    /// Every test asserts the expected behaviour, so a failing test demonstrates a bug.
    /// </summary>
    [TestClass]
    public class InsertRowCopySettingsPitfallTests
    {
        private static ExcelPackage NewPackage(out ExcelWorksheet ws)
        {
            var p = new ExcelPackage();
            ws = p.Workbook.Worksheets.Add("Sheet1");
            return p;
        }

        /// <summary>
        /// Excel reads relative references from the top-left cell of all areas of a rule, not from the first area.
        /// </summary>
        private static int AnchorRow(ExcelAddressBase address)
        {
            return address.GetAllAddresses().Min(x => x._fromRow);
        }

        private static bool Covers(ExcelAddressBase address, int row)
        {
            return address.GetAllAddresses().Any(x => x._fromRow <= row && x._toRow >= row);
        }

        #region Rules copied upwards

        /// <summary>
        /// The rule becomes B12,B3:B4 with the formula still written for row 12. Excel anchors it at B3,
        /// so row 3 tests A12 and row 12, which was correct before the insert, tests A21.
        /// </summary>
        [TestMethod]
        public void ConditionalFormattingCopiedFromBelowTestsItsOwnRow()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.ConditionalFormatting.AddExpression(new ExcelAddress("B10")).Formula = "$A10=1000";

                ws.InsertRow(3, 2, 10, eRowCopySettings.ConditionalFormatting);

                var rules = ws.ConditionalFormatting.ToList();
                foreach (var row in new[] { 3, 4, 12 })
                {
                    Assert.IsTrue(rules.Any(x => Covers(x.Address, row)), $"Row {row} has no rule");
                }
                foreach (var rule in rules)
                {
                    Assert.AreEqual($"$A{AnchorRow(rule.Address)}=1000", ((OfficeOpenXml.ConditionalFormatting.ExcelConditionalFormattingRule)rule).Formula);
                }
            }
        }

        /// <summary>
        /// Same cause as for conditional formatting.
        /// </summary>
        [TestMethod]
        public void DataValidationCopiedFromBelowTestsItsOwnRow()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.DataValidations.AddCustomValidation("C10").Formula.ExcelFormula = "$A10=1000";

                ws.InsertRow(3, 2, 10, eRowCopySettings.DataValidations);

                foreach (var row in new[] { 3, 4, 12 })
                {
                    Assert.IsTrue(ws.DataValidations.Any(x => Covers(x.Address, row)), $"Row {row} has no validation");
                }
                foreach (var dv in ws.DataValidations)
                {
                    var custom = (OfficeOpenXml.DataValidation.Contracts.IExcelDataValidationCustom)dv;
                    Assert.AreEqual($"$A{AnchorRow(dv.Address)}=1000", custom.Formula.ExcelFormula);
                }
            }
        }

        /// <summary>
        /// "Greater than the row above" copied from the row at the insert position. The insert has already changed the
        /// rule to B6&gt;B4, a distance of two rows, which is kept in the copy. Insert Copied Cells in Excel gives the same result.
        /// </summary>
        [TestMethod]
        public void ConditionalFormattingReferringToRowAboveIsCopiedAsInExcel()
        {
            using (var p = NewPackage(out var ws))
            {
                ws.ConditionalFormatting.AddExpression(new ExcelAddress("B5")).Formula = "B5>B4";

                ws.InsertRow(5, 1, 5, eRowCopySettings.ConditionalFormatting);

                var rule = ws.ConditionalFormatting.Single(x => Covers(x.Address, 5));
                Assert.AreEqual(5, AnchorRow(rule.Address));
                Assert.AreEqual("B5>B3", ((OfficeOpenXml.ConditionalFormatting.ExcelConditionalFormattingRule)rule).Formula);
            }
        }

        /// <summary>
        /// The rule is extended by the insert itself and then once more by the copy, so its address grows by one overlapping area per insert.
        /// </summary>
        [TestMethod]
        public void ConditionalFormattingAreasDoNotOverlapAfterInsertsInALoop()
        {
            using (var p = NewPackage(out var ws))
            {
                var cf = ws.ConditionalFormatting.AddGreaterThan(new ExcelAddress("A3"));
                cf.Formula = "1";

                for (var row = 3; row < 9; row++)
                {
                    ws.InsertRow(row, 1, row, eRowCopySettings.ConditionalFormatting);
                }

                var areas = cf.Address.GetAllAddresses();
                Assert.AreEqual(7, areas.Sum(x => x.Rows), $"Areas overlap: {cf.Address.Address}");
            }
        }

        #endregion

        #region Formulas

        /// <summary>
        /// Calculate turns ordinary formulas with range arithmetic into array formulas, which are skipped without warning.
        /// Without the call to Calculate the same formula is copied. Range.Copy copies it in both cases.
        /// </summary>
        [TestMethod]
        [DataRow("SUM(A3:B3*2)", "SUM(A6:B6*2)")]
        [DataRow("SUMPRODUCT(A3:B3*2)", "SUMPRODUCT(A6:B6*2)")]
        [DataRow("MAX(IF(A3:B3>1,A3:B3))", "MAX(IF(A6:B6>1,A6:B6))")]
        public void FormulaIsCopiedAfterCalculate(string formula, string expected)
        {
            using (var p = NewPackage(out var ws))
            {
                ws.Cells["A3"].Value = 1;
                ws.Cells["B3"].Value = 4;
                ws.Cells["D3"].Formula = formula;
                ws.Calculate();

                ws.InsertRow(6, 1, 3, eRowCopySettings.Formulas);

                Assert.AreEqual(expected, ws.Cells["D6"].Formula);
            }
        }

        #endregion

        #region Sparklines

        /// <summary>
        /// The original is moved down one row without its data range, so the copy above it gets the range one row up.
        /// Insert Copied Cells in Excel gives the same result.
        /// </summary>
        [TestMethod]
        public void SparklineCopiedFromRowAtInsertPositionIsCopiedAsInExcel()
        {
            using (var p = NewPackage(out var ws))
            {
                var slg = ws.SparklineGroups.Add(eSparklineType.Line, ws.Cells["D10"], ws.Cells["A2:A9"]);

                ws.InsertRow(10, 1, 10, eRowCopySettings.Sparklines);

                Assert.AreEqual("A1:A8", slg.Sparklines.Single(x => x.Cell.Row == 10).RangeAddress.LocalAddress);
            }
        }

        /// <summary>
        /// Not specific to the copy: a plain InsertRow(2, 2) moves the data range as well, even though no rows are inserted in Data.
        /// </summary>
        [TestMethod]
        public void SparklineWithDataOnAnotherWorksheetKeepsDataRange()
        {
            using (var p = NewPackage(out var ws))
            {
                var data = p.Workbook.Worksheets.Add("Data");
                var slg = ws.SparklineGroups.Add(eSparklineType.Line, ws.Cells["D3"], data.Cells["A3:C3"]);

                ws.InsertRow(2, 2);

                Assert.AreEqual("Data!A3:C3", slg.Sparklines[0].RangeAddress.FullAddress);
            }
        }

        #endregion

        #region Charts

        /// <summary>
        /// Only addresses with one column are extended, so the values get two more points than the categories.
        /// </summary>
        [TestMethod]
        public void MultiLevelCategoriesAreExtendedWithTheValues()
        {
            using (var p = NewPackage(out var ws))
            {
                var chart = ws.Drawings.AddBarChart("chart", eBarChartType.ColumnClustered);
                var serie = chart.Series.Add("C2:C5", "A2:B5");

                ws.InsertRow(6, 2, 5, eRowCopySettings.ChartSeries);

                Assert.AreEqual("Sheet1!C2:C7", serie.Series);
                Assert.AreEqual("Sheet1!A2:B7", serie.XSeries);
            }
        }

        #endregion
    }
}
