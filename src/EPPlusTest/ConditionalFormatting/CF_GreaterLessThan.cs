using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.ConditionalFormatting;

namespace EPPlusTest.ConditionalFormatting
{
    [TestClass]
    public class CF_GreaterLessThan : TestBase
    {
        private static ExcelWorksheet CreateTextSheet(ExcelPackage p)
        {
            var ws = p.Workbook.Worksheets.Add("Sheet1");
            ws.Cells["A1"].Value = "Apple";
            ws.Cells["A2"].Value = "m";
            ws.Cells["A3"].Value = "monkey";
            ws.Cells["A4"].Value = "Zebra";
            return ws;
        }

        private static ExcelWorksheet CreateNumericSheet(ExcelPackage p)
        {
            var ws = p.Workbook.Worksheets.Add("Sheet1");
            ws.Cells["A1"].Value = 5;
            ws.Cells["A2"].Value = 10;
            ws.Cells["A3"].Value = 15;
            //A4 is empty and is compared as zero.
            return ws;
        }

        private static bool[] Apply(ExcelWorksheet ws, ExcelConditionalFormattingRule rule)
        {
            return new[]
            {
                rule.ShouldApplyToCell(ws.Cells["A1"]),
                rule.ShouldApplyToCell(ws.Cells["A2"]),
                rule.ShouldApplyToCell(ws.Cells["A3"]),
                rule.ShouldApplyToCell(ws.Cells["A4"]),
            };
        }

        [TestMethod]
        public void GreaterThan_TextFormula_ComparesCellWithFormula()
        {
            using (var p = new ExcelPackage())
            {
                var ws = CreateTextSheet(p);
                var cf = ws.ConditionalFormatting.AddGreaterThan(ws.Cells["A1:A4"]);
                cf.Formula = "\"M\"";
                CollectionAssert.AreEqual(new[] { false, false, true, true }, Apply(ws, (ExcelConditionalFormattingRule)cf));
            }
        }

        [TestMethod]
        public void GreaterThanOrEqual_TextFormula_ComparesCellWithFormula()
        {
            using (var p = new ExcelPackage())
            {
                var ws = CreateTextSheet(p);
                var cf = ws.ConditionalFormatting.AddGreaterThanOrEqual(ws.Cells["A1:A4"]);
                cf.Formula = "\"M\"";
                CollectionAssert.AreEqual(new[] { false, true, true, true }, Apply(ws, (ExcelConditionalFormattingRule)cf));
            }
        }

        [TestMethod]
        public void LessThan_TextFormula_ComparesCellWithFormula()
        {
            using (var p = new ExcelPackage())
            {
                var ws = CreateTextSheet(p);
                var cf = ws.ConditionalFormatting.AddLessThan(ws.Cells["A1:A4"]);
                cf.Formula = "\"M\"";
                CollectionAssert.AreEqual(new[] { true, false, false, false }, Apply(ws, (ExcelConditionalFormattingRule)cf));
            }
        }

        [TestMethod]
        public void LessThanOrEqual_TextFormula_ComparesCellWithFormula()
        {
            using (var p = new ExcelPackage())
            {
                var ws = CreateTextSheet(p);
                var cf = ws.ConditionalFormatting.AddLessThanOrEqual(ws.Cells["A1:A4"]);
                cf.Formula = "\"M\"";
                CollectionAssert.AreEqual(new[] { true, true, false, false }, Apply(ws, (ExcelConditionalFormattingRule)cf));
            }
        }

        [TestMethod]
        public void GreaterLessThan_EmptyFormula_NeverApplies()
        {
            using (var p = new ExcelPackage())
            {
                var ws = CreateTextSheet(p);
                ws.Cells["A2"].Value = 5;
                var rules = new ExcelConditionalFormattingRule[]
                {
                    (ExcelConditionalFormattingRule)ws.ConditionalFormatting.AddGreaterThan(ws.Cells["A1:A4"]),
                    (ExcelConditionalFormattingRule)ws.ConditionalFormatting.AddGreaterThanOrEqual(ws.Cells["A1:A4"]),
                    (ExcelConditionalFormattingRule)ws.ConditionalFormatting.AddLessThan(ws.Cells["A1:A4"]),
                    (ExcelConditionalFormattingRule)ws.ConditionalFormatting.AddLessThanOrEqual(ws.Cells["A1:A4"]),
                };
                foreach (var rule in rules)
                {
                    CollectionAssert.AreEqual(new[] { false, false, false, false }, Apply(ws, rule), rule.Type.ToString());
                }
            }
        }

        [TestMethod]
        public void GreaterLessThan_NumericFormula_EmptyCellIsZero()
        {
            using (var p = new ExcelPackage())
            {
                var ws = CreateNumericSheet(p);
                var gt = ws.ConditionalFormatting.AddGreaterThan(ws.Cells["A1:A4"]);
                gt.Formula = "10";
                var gte = ws.ConditionalFormatting.AddGreaterThanOrEqual(ws.Cells["A1:A4"]);
                gte.Formula = "10";
                var lt = ws.ConditionalFormatting.AddLessThan(ws.Cells["A1:A4"]);
                lt.Formula = "10";
                var lte = ws.ConditionalFormatting.AddLessThanOrEqual(ws.Cells["A1:A4"]);
                lte.Formula = "10";

                CollectionAssert.AreEqual(new[] { false, false, true, false }, Apply(ws, (ExcelConditionalFormattingRule)gt));
                CollectionAssert.AreEqual(new[] { false, true, true, false }, Apply(ws, (ExcelConditionalFormattingRule)gte));
                CollectionAssert.AreEqual(new[] { true, false, false, true }, Apply(ws, (ExcelConditionalFormattingRule)lt));
                CollectionAssert.AreEqual(new[] { true, true, false, true }, Apply(ws, (ExcelConditionalFormattingRule)lte));
            }
        }
    }
}
