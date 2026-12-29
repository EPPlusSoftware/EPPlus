using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using System.Linq;

namespace EPPlusTest.DataValidation.InsertRowOptions
{
    [TestClass]
    public class InsertRowCopySettingsCompactPitfallTests
    {
        /// <summary>
        /// Excel reads a rule's relative references from its topmost row, so the formula must be written for that row.
        /// Whether the fix uses one rule or two doesn't matter.
        /// </summary>
        [TestMethod]
        public void RuleCopiedFromLowerRowTestsItsOwnRow()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.ConditionalFormatting.AddExpression("B10").Formula = "$A10=1000";

                ws.InsertRow(3, 1, 10, eRowCopySettings.ConditionalFormatting);

                foreach (var row in new[] { 3, 11 })
                {
                    var rule = ws.ConditionalFormatting.Single(x => x.Address.GetAllAddresses().Any(a => a._fromRow == row));
                    var topRow = rule.Address.GetAllAddresses().Min(a => a._fromRow);
                    Assert.AreEqual($"$A{topRow}=1000", rule.As.Expression.Formula, $"Rule on {rule.Address.Address}");
                }
            }
        }

        /// <summary>
        /// Same as for conditional formatting.
        /// </summary>
        [TestMethod]
        public void ValidationCopiedFromLowerRowTestsItsOwnRow()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.DataValidations.AddCustomValidation("B10").Formula.ExcelFormula = "$A10=1000";

                ws.InsertRow(3, 1, 10, eRowCopySettings.DataValidations);

                foreach (var row in new[] { 3, 11 })
                {
                    var dv = ws.DataValidations.Single(x => x.Address.GetAllAddresses().Any(a => a._fromRow == row));
                    var topRow = dv.Address.GetAllAddresses().Min(a => a._fromRow);
                    Assert.AreEqual($"$A{topRow}=1000", dv.As.CustomValidation.Formula.ExcelFormula, $"Validation on {dv.Address.Address}");
                }
            }
        }

        /// <summary>
        /// B11>B5 can't be moved up to row 3, so the rules are not copied and the original row keeps working.
        /// </summary>
        [TestMethod]
        public void RulesAreNotCopiedIfAReferenceWouldLeaveTheWorksheet()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var cf = ws.ConditionalFormatting.AddExpression("B10");
                cf.Formula = "B10>B4";
                var dv = ws.DataValidations.AddCustomValidation("B10");
                dv.Formula.ExcelFormula = "B10>B4";

                ws.InsertRow(3, 1, 10, eRowCopySettings.ConditionalFormatting | eRowCopySettings.DataValidations);

                Assert.AreEqual("B11", cf.Address.Address);
                Assert.AreEqual("B11>B5", cf.Formula);
                Assert.AreEqual("B11", dv.Address.Address);
                Assert.AreEqual("B11>B5", dv.Formula.ExcelFormula);
            }
        }

        /// <summary>
        /// Calculate stores SUM(A3:B3*2) as a dynamic array formula. It must be copied whether or not Calculate has been called.
        /// </summary>
        [TestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public void FormulaIsCopiedWithAndWithoutCalculate(bool calculate)
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["D3"].Formula = "SUM(A3:B3*2)";
                if (calculate) ws.Calculate();

                ws.InsertRow(6, 1, 3, eRowCopySettings.Formulas);

                Assert.AreEqual("SUM(A6:B6*2)", ws.Cells["D6"].Formula);
            }
        }

        [TestMethod]
        public void CopiedDynamicArrayIsStillDynamicAfterSaveWithoutCalculate()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["D3"].Formula = "SUM(A3:B3*2)";
                ws.Calculate();

                ws.InsertRow(6, 1, 3, eRowCopySettings.Formulas);
                p.Save();

                using (var p2 = new ExcelPackage(p.Stream))
                {
                    var ws2 = p2.Workbook.Worksheets[0];
                    Assert.AreEqual("SUM(A6:B6*2)", ws2.Cells["D6"].Formula);
                    Assert.IsTrue(p2.Workbook.Metadata.IsFormulaDynamic(ws2._metadataStore.GetValue(6, 4).cm));
                }
            }
        }

        [TestMethod]
        public void OnlyTheFirstCellOfASpillingFormulaIsCopied()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["D3"].Formula = "A3:B3*2";
                ws.Calculate();

                ws.InsertRow(6, 1, 3, eRowCopySettings.Formulas);
                Assert.AreEqual("A6:B6*2", ws.Cells["D6"].Formula);
                Assert.AreEqual("", ws.Cells["E6"].Formula);

                ws.Cells["A6"].Value = 1;
                ws.Cells["B6"].Value = 4;
                ws.Calculate();
                Assert.AreEqual(2d, ws.Cells["D6"].Value);
                Assert.AreEqual(8d, ws.Cells["E6"].Value);
            }
        }

        /// <summary>
        /// Single cells with UseImplicitItersection and shared formulas return the value from their own row, and so must their copies.
        /// </summary>
        [TestMethod]
        [DataRow("D3")]
        [DataRow("D3:D4")]
        public void CopiedFormulaKeepsImplicitIntersection(string address)
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                for (var row = 1; row <= 10; row++) ws.Cells[row, 1].Value = row;
                ws.Cells[address].Formula = "$A$1:$A$20";
                if (address == "D3") ws.Cells[address].UseImplicitItersection = true;

                ws.InsertRow(8, 1, 3, eRowCopySettings.Formulas);
                ws.Cells["A8"].Value = 100;
                ws.Calculate();

                Assert.AreEqual(100, ws.Cells["D8"].Value);
                Assert.IsNull(ws.Cells["D9"].Value);
            }
        }

        /// <summary>
        /// Insert Copied Cells in Excel gives A3:A9 for both loops.
        /// </summary>
        [TestMethod]
        [DataRow(0)]    // Always insert at row 3
        [DataRow(1)]    // Insert at row 3, 4, 5...
        public void RuleCopiedInALoopKeepsOneArea(int step)
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var cf = ws.ConditionalFormatting.AddExpression("A3");
                cf.Formula = "$A3>1";

                for (var i = 0; i < 6; i++)
                {
                    var row = 3 + i * step;
                    ws.InsertRow(row, 1, row, eRowCopySettings.ConditionalFormatting);
                }

                Assert.AreEqual("A3:A9", cf.Address.Address);
                Assert.AreEqual("$A3>1", cf.Formula);
            }
        }

        /// <summary>
        /// The insert extends A3 to A3:A4, so there is nothing left to copy to row 4.
        /// </summary>
        [TestMethod]
        public void RuleIsNotCopiedToRowsItAlreadyCovers()
        {
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var cf = ws.ConditionalFormatting.AddExpression("A3,A4");
                cf.Formula = "$A3>1";

                ws.InsertRow(4, 1, 4, eRowCopySettings.ConditionalFormatting);

                Assert.AreEqual("A3:A4,A5", cf.Address.Address);
            }
        }
    }
}
