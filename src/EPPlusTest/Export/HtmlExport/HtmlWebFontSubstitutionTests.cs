using Microsoft.VisualStudio.TestTools.UnitTesting;
using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Export.HtmlExport;
using OfficeOpenXml.Table;
using System;

namespace EPPlusTest.Export.HtmlExport
{
    /// <summary>
    /// Tests for <see cref="HtmlExportSettings.SubstituteWebFonts"/>: cell fonts and svg drawings use the
    /// web substitutes of the font configuration, e.g. Calibri for Aptos Narrow.
    /// </summary>
    [TestClass]
    public class HtmlWebFontSubstitutionTests : TestBase
    {
        private static ExcelWorksheet AddSheet(ExcelPackage p)
        {
            var ws = p.Workbook.Worksheets.Add("Sheet1");
            ws.Cells["A1"].Value = "Name";
            ws.Cells["B1"].Value = "Value";
            ws.Cells["A2"].Value = "Row 1";
            ws.Cells["B2"].Value = 1;
            ws.Cells["A3"].Value = "Row 2";
            ws.Cells["B3"].Value = 2;
            return ws;
        }

        private static string NormalFont(ExcelPackage p)
        {
            return p.Workbook.Styles.GetNormalStyle().Style.Font.Name;
        }

        [TestMethod]
        public void SubstituteWebFonts_DefaultsToTrue()
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddSheet(p);
                Assert.IsTrue(ws.Cells["A1:B3"].CreateHtmlExporter().Settings.SubstituteWebFonts);
            }
        }

        [TestMethod]
        public void Range_NormalFont_IsSubstituted()
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddSheet(p);
                Assert.AreEqual("Aptos Narrow", NormalFont(p), "Test setup: a new workbook uses Aptos Narrow.");

                var css = ws.Cells["A1:B3"].CreateHtmlExporter().GetCssString();

                StringAssert.Contains(css, "font-family:Calibri, ");
                Assert.IsFalse(css.Contains("Aptos Narrow"));
            }
        }

        [TestMethod]
        public void Range_SubstituteWebFontsFalse_KeepsFontNames()
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddSheet(p);
                ws.Cells["A2"].Style.Font.Name = "Aptos";

                var exporter = ws.Cells["A1:B3"].CreateHtmlExporter();
                exporter.Settings.SubstituteWebFonts = false;
                var css = exporter.GetCssString();

                StringAssert.Contains(css, "font-family:Aptos Narrow, ");
                StringAssert.Contains(css, "font-family:Aptos, ");
                Assert.IsFalse(css.Contains("font-family:Calibri, "));
                Assert.IsFalse(css.Contains("font-family:Arial, "));
            }
        }

        [TestMethod]
        public void Range_CellFont_IsSubstituted_UnmappedFontIsKept()
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddSheet(p);
                ws.Cells["A2"].Style.Font.Name = "Aptos";
                ws.Cells["B2"].Style.Font.Name = "Consolas";

                var css = ws.Cells["A1:B3"].CreateHtmlExporter().GetCssString();

                StringAssert.Contains(css, "font-family:Arial, ");
                StringAssert.Contains(css, "font-family:Consolas, ");
                Assert.IsFalse(css.Contains("font-family:Aptos, "));
            }
        }

        [TestMethod]
        public void Range_SubstitutesFromTheWorkbookFontConfiguration()
        {
            using (var p = new ExcelPackage())
            {
                p.Workbook.ConfigureFonts(cfg => cfg.WebFontSubstitutions["Aptos Narrow"] = "Verdana");
                var ws = AddSheet(p);

                var css = ws.Cells["A1:B3"].CreateHtmlExporter().GetCssString();

                StringAssert.Contains(css, "font-family:Verdana, ");
            }
        }

        [TestMethod]
        public void Table_NormalFont_IsSubstituted_AndCanBeTurnedOff()
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddSheet(p);
                var table = ws.Tables.Add(ws.Cells["A1:B3"], "Table1");
                table.TableStyle = TableStyles.Medium2;

                StringAssert.Contains(table.CreateHtmlExporter().GetCssString(), "font-family:Calibri, ");

                var exporter = table.CreateHtmlExporter();
                exporter.Settings.SubstituteWebFonts = false;
                var css = exporter.GetCssString();
                StringAssert.Contains(css, "font-family:Aptos Narrow, ");
                Assert.IsFalse(css.Contains("font-family:Calibri, "));
            }
        }

        [TestMethod]
        public void Settings_CopyAndResetToDefault_IncludeSubstituteWebFonts()
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddSheet(p);
                var source = ws.Cells["A1:B3"].CreateHtmlExporter().Settings;
                source.SubstituteWebFonts = false;

                var target = ws.Cells["A1:B3"].CreateHtmlExporter().Settings;
                target.Copy(source);
                Assert.IsFalse(target.SubstituteWebFonts);

                target.ResetToDefault();
                Assert.IsTrue(target.SubstituteWebFonts);

                var table = ws.Tables.Add(ws.Cells["A1:B3"], "Table1");
                var tableSettings = table.CreateHtmlExporter().Settings;
                tableSettings.SubstituteWebFonts = false;
                tableSettings.ResetToDefault();
                Assert.IsTrue(tableSettings.SubstituteWebFonts);
            }
        }

        // -----------------------------------------------------------------------------------------
        // Fallback fonts and generic family
        // -----------------------------------------------------------------------------------------

        [TestMethod]
        public void Range_FontFamily_HasFallbacksAndGenericFamily()
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddSheet(p);
                ws.Cells["A2"].Style.Font.Name = "Times New Roman";
                ws.Cells["B2"].Style.Font.Name = "Consolas";

                var css = ws.Cells["A1:B3"].CreateHtmlExporter().GetCssString();

                StringAssert.Contains(css, "font-family:Calibri, Carlito, Liberation Sans, Arial, Helvetica, sans-serif;");
                StringAssert.Contains(css, "font-family:Times New Roman, Tinos, Liberation Serif, Times, Nimbus Roman, serif;");
                StringAssert.Contains(css, "font-family:Consolas, Cascadia Mono, Cascadia Code, Inconsolata, Liberation Mono, Menlo, Courier New, monospace;");
            }
        }

        [TestMethod]
        public void Range_SubstituteWebFontsFalse_KeepsFontFirst_WithItsFallbacks()
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddSheet(p);
                var exporter = ws.Cells["A1:B3"].CreateHtmlExporter();
                exporter.Settings.SubstituteWebFonts = false;

                StringAssert.Contains(exporter.GetCssString(),
                    "font-family:Aptos Narrow, Carlito, Calibri, Liberation Sans Narrow, Arial Narrow, Liberation Sans, Arial, sans-serif;");
            }
        }

        [TestMethod]
        public void Range_UnknownFont_GetsSansSerif_UserChainIsUsed()
        {
            using (var p = new ExcelPackage())
            {
                p.Workbook.ConfigureFonts(cfg => cfg.FontFallbacks["My Serif"] = new[] { "Georgia" });
                var ws = AddSheet(p);
                ws.Cells["A2"].Style.Font.Name = "No Such Font";
                ws.Cells["B2"].Style.Font.Name = "My Serif";

                var css = ws.Cells["A1:B3"].CreateHtmlExporter().GetCssString();

                StringAssert.Contains(css, "font-family:No Such Font, sans-serif;");
                StringAssert.Contains(css, "font-family:My Serif, Georgia, serif;");
            }
        }

        [TestMethod]
        public void Range_RichText_RunHasFallbacks()
        {
            using (var p = new ExcelPackage())
            {
                var html = AddRichTextSheet(p).Cells["A1:B3"].CreateHtmlExporter().GetHtmlString();
                StringAssert.Contains(html, "font-family:Arial, Arimo, Liberation Sans, Helvetica, Nimbus Sans, sans-serif;");
            }
        }

        // -----------------------------------------------------------------------------------------
        // Rich text cells
        // -----------------------------------------------------------------------------------------

        private static ExcelWorksheet AddRichTextSheet(ExcelPackage p)
        {
            var ws = AddSheet(p);
            var rt = ws.Cells["A2"].RichText;
            rt.Clear();
            var first = rt.Add("Rich ");
            first.FontName = "Aptos";
            var second = rt.Add("text");
            second.FontName = "Consolas";
            return ws;
        }

        [TestMethod]
        public void Range_RichText_RunFontsAreSubstituted()
        {
            using (var p = new ExcelPackage())
            {
                var html = AddRichTextSheet(p).Cells["A1:B3"].CreateHtmlExporter().GetHtmlString();

                StringAssert.Contains(html, "font-family:Arial, ");
                StringAssert.Contains(html, "font-family:Consolas, ");
                Assert.IsFalse(html.Contains("font-family:Aptos, "));
            }
        }

        [TestMethod]
        public void Range_RichText_SubstituteWebFontsFalse_KeepsRunFonts()
        {
            using (var p = new ExcelPackage())
            {
                var exporter = AddRichTextSheet(p).Cells["A1:B3"].CreateHtmlExporter();
                exporter.Settings.SubstituteWebFonts = false;
                var html = exporter.GetHtmlString();

                StringAssert.Contains(html, "font-family:Aptos, ");
                Assert.IsFalse(html.Contains("font-family:Arial, "));
            }
        }

        [TestMethod]
        public void Table_RichText_RunFontsAreSubstituted()
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddRichTextSheet(p);
                var table = ws.Tables.Add(ws.Cells["A1:B3"], "Table1");

                var html = table.CreateHtmlExporter().GetHtmlString();

                StringAssert.Contains(html, "font-family:Arial, ");
                Assert.IsFalse(html.Contains("font-family:Aptos, "));
            }
        }

        [TestMethod]
        public void RichTextCollection_HtmlText_IsNotSubstituted()
        {
            using (var p = new ExcelPackage())
            {
                var ws = AddRichTextSheet(p);
                StringAssert.Contains(ws.Cells["A2"].RichText.HtmlText, "font-family:Aptos;");
            }
        }

        // -----------------------------------------------------------------------------------------
        // Svg drawings follow the export setting. SvgOptions can override it, but this project does not
        // reference EPPlus.DrawingRenderer, where SvgRenderOptions is defined, so that is not tested here.
        // -----------------------------------------------------------------------------------------

        private static string ExportWithChart(ExcelWorksheet ws, Action<HtmlRangeExportSettings> configure)
        {
            var chart = ws.Drawings.AddChart("Chart1", eChartType.ColumnClustered);
            chart.Series.Add(ws.Cells["B2:B3"], ws.Cells["A2:A3"]);
            chart.SetPosition(4, 0, 0, 0);
            chart.SetSize(400, 300);
            chart.Title.Text = "Title";
            chart.Title.Font.LatinFont = "Aptos Narrow";

            var exporter = ws.Cells["A1:F20"].CreateHtmlExporter();
            exporter.Settings.Drawings.Include = eDrawingInclude.IncludeInHtmlOnly;
            exporter.Settings.Drawings.ThrowOnDrawingRenderError = true;
            configure?.Invoke(exporter.Settings);
            return exporter.GetHtmlString();
        }

        [TestMethod]
        public void Chart_FollowsSubstituteWebFonts()
        {
            using (var p = new ExcelPackage())
            {
                var html = ExportWithChart(AddSheet(p), null);
                StringAssert.Contains(html, "<svg");
                Assert.IsFalse(html.Contains("'Aptos Narrow'"), "The svg text is substituted by default.");
            }

            using (var p = new ExcelPackage())
            {
                var html = ExportWithChart(AddSheet(p), s => s.SubstituteWebFonts = false);
                StringAssert.Contains(html, "'Aptos Narrow'");
            }
        }
    }
}
