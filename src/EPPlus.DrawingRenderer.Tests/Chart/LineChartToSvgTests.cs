using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Chart.Style;
using OfficeOpenXml.Export.HtmlExport;
using OfficeOpenXml.Style;
using OfficeOpenXml.Table;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EPPlus.Export.ImageRenderer.Tests.Chart
{
    [TestClass]
    public class LineChartToSvgTests : TestBase
    {
        [TestMethod]
        public void GenerateSvgForLineCharts_sheet1()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("ChartForSvg.xlsx"))
            {
                var ws = p.Workbook.Worksheets[0];

                var ix = 5;
                var c = ws.Drawings[ix];
                var svg = c.ToSvg();
                SaveTextFileToWorkbook($"svg\\ChartForSvg_ind{ix++}.svg", svg);

                for (int i = 0; i < ws.Drawings.Count; i++)
                {
                    var c1 = ws.Drawings[i];
                    var svg1 = c1.ToSvg();
                    SaveTextFileToWorkbook($"svg\\ChartForSvg{i}.svg", svg1);
                }
            }
        }

        [TestMethod]
        public void GenerateSvgForLineCharts_sheet2()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("ChartForSvg.xlsx"))
            {
                var ws = p.Workbook.Worksheets[1];
                //var ix = 1;
                //var c = ws.Drawings[ix];
                //var svg = c.ToSvg();
                //SaveTextFileToWorkbook($"svg\\ChartForSvg_sheet2_{ix++}.svg", svg);
                var ix = 1;

                //var svg1 = ws.Drawings[0].ToSvg();
                //SaveTextFileToWorkbook($"svg\\ChartForSvg_sheet2_{ix++}.svg", svg1);
                foreach (ExcelChart c in ws.Drawings)
                {
                    var svg = c.ToSvg();
                    SaveTextFileToWorkbook($"svg\\ChartForSvg_sheet2_{ix++}.svg", svg);
                }
            }
        }
        [TestMethod]
        public void GenerateSvgForLineCharts_sheet3()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("ChartForSvg.xlsx"))
            {
                var ws = p.Workbook.Worksheets[2];
                //var ix = 0;
                //var c = ws.Drawings[ix];
                //var svg = c.ToSvg();
                //SaveTextFileToWorkbook($"svg\\chartforsvg_sheet3_{ix++}.svg", svg);
                var ix = 1;
                foreach (ExcelChart c in ws.Drawings)
                {
                    var svg = c.ToSvg();
                    SaveTextFileToWorkbook($"svg\\ChartForSvg_Sheet3{ix++}.svg", svg);
                }
            }
        }

        [TestMethod]
        public void GenerateSvgForLineCharts()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("LineChartRenderTest.xlsx"))
            {
                var ws = p.Workbook.Worksheets[0];
                //var ix = 1;
                //var c = ws.Drawings[ix];
                //var svg = c.ToSvg();
                //SaveTextFileToWorkbook($"svg\\LineChartForSvg_Single{ix++}.svg", svg);
                var ix = 1;
                foreach (ExcelChart c in ws.Drawings)
                {
                    var svg = c.ToSvg();
                    SaveTextFileToWorkbook($"svg\\LineChartForSvg{ix++}.svg", svg);
                }
            }
        }

        [TestMethod]
        public void GenerateSvgForLineCharts3()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("LineChartRenderTest.xlsx"))
            {
                var ws = p.Workbook.Worksheets[0];
                //var ix = 1;
                //var c = ws.Drawings[ix];
                //var svg = c.ToSvg();
                //SaveTextFileToWorkbook($"svg\\LineChartForSvg_Single{ix++}.svg", svg);
                var ix = 2;
                for (int i = ix; i < ws.Drawings.Count; i++)
                {
                    var svg = ws.Drawings[i].ToSvg();
                    SaveTextFileToWorkbook($"svg\\LineChartForSvg{ix++}.svg", svg);
                }
            }
        }

        [TestMethod]
        public void GenerateSvgForCharts_SecondaryAxis_sheet1()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("ChartForSvg_SecondaryAxis.xlsx"))
            {
                var ws = p.Workbook.Worksheets[0];
                //var ix = 3;
                //var c1 = ws.Drawings[ix];
                //var svg = c1.ToSvg();
                //SaveTextFileToWorkbook($"svg\\ChartTestSecAxis{ix++}.svg", svg);
                var ix = 1;
                foreach (ExcelChart c in ws.Drawings)
                {
                    var svg = c.ToSvg();
                    SaveTextFileToWorkbook($"svg\\ChartForSvg_SecAxis{ix++}.svg", svg);
                }
            }
        }
        [TestMethod]
        public void GenerateSvgForCharts_SecondaryAxis_sheet2()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("ChartForSvg_SecondaryAxis.xlsx"))
            {
                var ws = p.Workbook.Worksheets[1];

                var idx = 3;
                var c1 = ws.Drawings[idx];
                var svg = c1.ToSvg();
                SaveTextFileToWorkbook($"svg\\ChartForSvg_Sheet2_SecAxis{idx+1}.svg", svg);
                //var ix = 2;
                //var c = ws.Drawings[ix];
                //var svg = renderer.RenderDrawingToSvg(c);
                //SaveTextFileToWorkbook($"svg\\ChartForSvg_Sheet2_SecAxis{ix++}.svg", svg);
                var ix = 1;
                foreach (ExcelChart c in ws.Drawings)
                {
                    var svg2 = c.ToSvg();
                    SaveTextFileToWorkbook($"svg\\ChartForSvg_Sheet2_SecAxis{ix++}.svg", svg2);
                }
            }
        }
        [TestMethod]
        public void GenerateSvgForCharts_SecondaryAxis_sheet3()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("ChartForSvg_SecondaryAxis.xlsx"))
            {
                var ws = p.Workbook.Worksheets[2];
                //var ix = 1;
                //var c = ws.Drawings[ix];
                //var svg = c.ToSvg();
                //SaveTextFileToWorkbook($"svg\\ChartForSvg_sheet3_{ix++}.svg", svg);
                var ix = 1;
                foreach (ExcelChart c in ws.Drawings)
                {
                    var svg = c.ToSvg();
                    SaveTextFileToWorkbook($"svg\\ChartForSvg_Sheet3_SecAxis{ix++}.svg", svg);
                }
            }
        }

        [TestMethod]
        public void GenerateSimplestChart()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("SimplestChart.xlsx"))
            {
                var c = p.Workbook.Worksheets[0].Drawings[0];

                var svg = c.ToSvg();
                SaveTextFileToWorkbook($"svg\\SimplestChartTitle.svg", svg);
            }
        }


        [TestMethod]
        public void GenerateDataLabels()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("datalabelsSvg.xlsx"))
            {
                var c = p.Workbook.Worksheets[0].Drawings[0];

                var svg = c.ToSvg();
                SaveTextFileToWorkbook($"svg\\datalabelsAttempt.svg", svg);
            }
        }



        [TestMethod]
        public void GenerateDataLabelsTrueMost()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("datalabelsSvgTrueMostWithFill.xlsx"))
            {
                var c = p.Workbook.Worksheets[0].Drawings[0];

                var svg = c.ToSvg();
                SaveTextFileToWorkbook($"svg\\datalabelsSvgTrueMostWithFill.svg", svg);
            }
        }

        [TestMethod]
        public void GenerateDataLabelsTrueMostAndManualLayout()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("datalabelsSvgTrueMostWithFillANDManual.xlsx"))
            {
                var c = p.Workbook.Worksheets[0].Drawings[0];

                var svg = c.ToSvg();
                SaveTextFileToWorkbook($"svg\\datalabelsSvgTrueMostWithFillAndManual.svg", svg);
            }
        }

        [TestMethod]
        public void GenerateDatalabelsLeaderLines()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("datalabelsSvgLeaderLinesAdjustedToBeSimilar.xlsx"))
            {
                var c = p.Workbook.Worksheets[0].Drawings[0];

                var svg = c.ToSvg();
                SaveTextFileToWorkbook($"svg\\datalabelsSvgLeaderLines.svg", svg);
            }
        }


        [TestMethod]
        public void GenerateDatalabelsRightAlignedWithBg()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("datalabelsSvgRightAlignedWithBg.xlsx"))
            {
                var c = p.Workbook.Worksheets[0].Drawings[0];

                var svg = c.ToSvg();
                SaveTextFileToWorkbook($"svg\\datalabelsSvgLeaderLinesBg.svg", svg);
            }
        }

        [TestMethod]
        public void GenerateSimpleLineChart()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("defChartLine3Points.xlsx"))
            {
                var c = p.Workbook.Worksheets[0].Drawings[0];

                var svg = c.ToSvg();
                SaveTextFileToWorkbook($"svg\\defChartLine3Points.svg", svg);
            }
        }
        [TestMethod]
        public void GenerateSvgForLineCharts_AxisAlign_sheet1()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("HorizontalAxisAlign.xlsx"))
            {
                var ws = p.Workbook.Worksheets[0];

                //var ix = 3;
                //var c = ws.Drawings[ix];
                //var svg = c.ToSvg();
                //SaveTextFileToWorkbook($"svg\\HorizontalAxisChartForSvg{ix++}.svg", svg);

                for (int i = 0; i < ws.Drawings.Count; i++)
                {
                    var c = ws.Drawings[i];
                    var svg = c.ToSvg();
                    SaveTextFileToWorkbook($"svg\\HorizontalAxisChartForSvg{i}.svg", svg);
                }
            }
        }
        [TestMethod]
        public void GenerateEPPlusLineCharts()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("3.3-FxReportFromDatabase.xlsx"))
            {
                var ws = p.Workbook.Worksheets[0];

                for (int i = 0; i < ws.Drawings.Count; i++)
                {
                    var c = ws.Drawings[i];
                    var svg = c.ToSvg();
                    SaveTextFileToWorkbook($"svg\\FxLineChart{i}.svg", svg);
                }
            }
        }
        [TestMethod]
        public void GenerateLineChartWithDropLine()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("5.3-ChartsAndThemes-IntegralTheme.xlsx"))
            {
                var ws = p.Workbook.Worksheets[1];

                //var ix = 1;
                //var c = ws.Drawings[ix];
                //var svg = c.ToSvg();
                //SaveTextFileToWorkbook($"svg\\5.3-SampleLines{ix}.svg", svg);

                for (int i = 0; i < ws.Drawings.Count; i++)
                {
                    var c = ws.Drawings[i];
                    var svg = c.ToSvg();
                    SaveTextFileToWorkbook($"svg\\5.3-SampleLines{i}.svg", svg);
                }
            }
        }
        [TestMethod]
        public void GenerateBlazorSample1()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("BlazorSample1.xlsx"))
            {
                var ws = p.Workbook.Worksheets[1];

                //var ix = 1;
                //var c = ws.Drawings[ix];
                //var svg = c.ToSvg();
                //SaveTextFileToWorkbook($"svg\\5.3-SampleLines{ix}.svg", svg);

                for (int i = 0; i < ws.Drawings.Count; i++)
                {
                    var c = ws.Drawings[i];
                    var svg = c.ToSvg();
                    SaveTextFileToWorkbook($"svg\\BlazorSample1{i}.svg", svg);
                }
            }
        }
        [TestMethod]
        public async Task HtmlExportWithLineChart()
        {
            using (var package = new ExcelPackage())
            {
                var style = TableStyles.Dark3;
                var sheet = package.Workbook.Worksheets.Add("Html export sample 8");
                var csvFileInfo = new FileInfo(Path.Combine(_dataPath, $"currencies2011weekly.csv"));
                if (csvFileInfo.Exists == false) return;
                var format = new ExcelTextFormat
                {
                    Delimiter = ';',
                    Culture = CultureInfo.InvariantCulture,
                    DataTypes = new eDataTypes[] { eDataTypes.DateTime, eDataTypes.Number, eDataTypes.Number, eDataTypes.Number, eDataTypes.Number }
                };
                var tableRange = sheet.Cells["A15"].LoadFromText(csvFileInfo, format, style, true);

                sheet.Cells["B1:E1"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
                sheet.Cells[tableRange.Start.Row, 1, tableRange.End.Row, 1].Style.Numberformat.Format = "yyyy-MM-dd";
                sheet.Cells[tableRange.Start.Row, 2, tableRange.End.Row, 5].Style.Numberformat.Format = "#,##0.0000";
                tableRange.AutoFitColumns();

                var table = sheet.Tables.GetFromRange(tableRange);
                table.ShowFirstColumn = true;
                var chart = sheet.Drawings.AddLineChart("LineChart1", eLineChartType.Line);

                var serie1 = chart.Series.Add(tableRange.TakeColumnsBetween(1, 1).SkipRows(1), tableRange.TakeColumns(1).SkipRows(1));
                serie1.HeaderAddress = sheet.Cells["B15"];

                var serie2 = chart.Series.Add(tableRange.TakeColumnsBetween(2, 1).SkipRows(1), tableRange.TakeColumns(1).SkipRows(1));
                serie2.HeaderAddress = sheet.Cells["C15"];

                var serie3 = chart.Series.Add(tableRange.TakeColumnsBetween(3, 1).SkipRows(1), tableRange.TakeColumns(1).SkipRows(1));
                serie3.HeaderAddress = sheet.Cells["D15"];

                chart.SetPosition(0, 0);
                chart.To.Row = 14;
                chart.To.Column = 10;
                chart.StyleManager.SetChartStyle(ePresetChartStyle.LineChartStyle5);

                var textBox = sheet.Drawings.AddShape("InfoBox", eShapeStyle.RoundRect);
                textBox.RichText.Add("This is a line chart with data from the table below. The chart is exported as SVG when exporting to HTML. Sizes and positions in this export are absolute.");
                textBox.SetPosition(2, 0, 12, 0);
                textBox.SetSize(300, 200);

                var exporter = sheet.Cells.CreateHtmlExporter();
                var settings = exporter.Settings;
                settings.Drawings.Include = eDrawingInclude.Include;
                settings.Culture = CultureInfo.InvariantCulture;
                settings.SetRowHeight = true;
                settings.SetColumnWidth = true;
                settings.TableId = "currency-table";
                settings.AdditionalTableClassNames.Add("table");
                settings.AdditionalTableClassNames.Add("table-sm");
                settings.AdditionalTableClassNames.Add("table-borderless");
                settings.Drawings.Position = eDrawingPosition.Absolute;
                //SaveWorkbook("HtmlExportWithLineChart.xlsx", package);
                // export css and html
                //var html = exporter.GetHtmlString();
                //var css = exporter.GetCssString();
                var html = await exporter.GetSinglePageAsync();

                SaveSvg("HtmlExportWithLineChart.html", html);
            }

        }
        [TestMethod]
        public async Task HtmlExportWithColumnGradient()
        {
            using var package = CreateWorkbook(eChartType.ColumnClustered, ePresetChartStyleMultiSeries.ColumnChartStyle9);
            var ws = package.Workbook.Worksheets[0];
            var svg = ws.Drawings[0].ToSvg();
            SaveSvg("ColumnGradient.svg", svg);

            var fi = GetOutputFile("", "ColumnGradient.xlsx");
            package.SaveAs(fi.FullName);
        }
        [TestMethod]
        public async Task HtmlExportWithPieWithDatalabels()
        {
            using var package = CreateWorkbook(eChartType.PieExploded, ePresetChartStyleMultiSeries.PieChartStyle7);
            var ws = package.Workbook.Worksheets[0];
            var svg = ws.Drawings[0].ToSvg();

            var of = GetOutputFile("", "PieChartHtml_dlbls.xlsx");
            package.SaveAs(of);

            var pChart = ws.Drawings[0].As.Chart.PieChart;
            pChart.DataLabel.ShowLegendKey = true;

            var svgWithLegendKey = ws.Drawings[0].ToSvg();

            var of2 = GetOutputFile("", "PieChartHtml_dlbls_legendKey.xlsx");
            package.SaveAs(of2);

            SaveSvg("PieWithDataLabels.svg", svg);
            SaveSvg("PieWithDataLabels_WithLegendKey.svg", svgWithLegendKey);
        }

        [TestMethod]
        public async Task HtmlExportWithPieWithDatalabelsBlue()
        {
            using var package = CreateWorkbook(eChartType.PieExploded, ePresetChartStyleMultiSeries.PieChartStyle7);
            var ws = package.Workbook.Worksheets[0];

            var pChart = ws.Drawings[0].As.Chart.PieChart;
            pChart.DataLabel.TextSettings.Fill.Color = Color.Blue;

            var svg = ws.Drawings[0].ToSvg();

            var of = GetOutputFile("", "PieChartHtml_dlbls_blue.xlsx");
            package.SaveAs(of);
            pChart.DataLabel.ShowLegendKey = true;

            var svgWithLegendKey = ws.Drawings[0].ToSvg();

            var of2 = GetOutputFile("", "PieChartHtml_dlbls_legendKey_blue.xlsx");
            package.SaveAs(of2);

            SaveSvg("PieWithDataLabels_blue.svg", svg);
            SaveSvg("PieWithDataLabels_WithLegendKey_blue.svg", svgWithLegendKey);
        }

        [TestMethod]
        public async Task HtmlExportCombo()
        {
            using var package = CreateWorkbook(eChartType.Area, ePresetChartStyleMultiSeries.ComboChartStyle1);
            var sheet = package.Workbook.Worksheets[0];
            var exporter = sheet.Cells.CreateHtmlExporter();
            var settings = exporter.Settings;
            settings.Drawings.Include = eDrawingInclude.IncludeInCssOnly; // Exclude the chart from the HTML export, we will export it as a separate SVG. Optinally you could use the eDrawingInclude.IncludeAsClass option to include the chart in the HTML export as a class.
            settings.Culture = CultureInfo.InvariantCulture;

            settings.TableId = "currency-table";
            settings.AdditionalTableClassNames.Add("table");
            settings.AdditionalTableClassNames.Add("table-sm");
            settings.AdditionalTableClassNames.Add("table-borderless");

            var Html = await exporter.GetHtmlStringAsync(); // Get the HTML string for the worksheet without the chart as a table.
            var Css = await exporter.GetCssStringAsync();   //Get the CSS string for the worksheet without the chart as a table. You could include the drawing in the css as a class, but in this case we want to export the chart as a separate SVG.
            var SvgChart = sheet.Drawings[0].ToSvg(x => { x.SvgSize.Width.SetPercent(100); x.SvgSize.Height.Remove(); });       //Get the chart as a separate SVG string.
        }

        [TestMethod]
        public async Task SavingWorkbookPieChartDatalabels()
        {
            using var p = new ExcelPackage();
            var ws = p.Workbook.Worksheets.Add("ws1");
            ws.Cells["A1"].Value = 5;
            ws.Cells["A2"].Value = 10;
            ws.Cells["A3"].Value = 15;

            var myPie = ws.Drawings.AddPieChart("myPie", ePieChartType.Pie);
            myPie.Series.Add(ws.Cells["A1:A3"].TakeSingleColumn(0));

            myPie.DataLabel.ShowPercent = true;

            var of = GetOutputFile("", "PieChartHtml_dlbls_simple.xlsx");
            p.SaveAs(of);
        }

        public class RegionalSales
        {
            public string Region { get; set; }
            public int SoldUnits { get; set; }
            public double TotalSales { get; set; }
            public double Margin { get; set; }
        }

        private static List<RegionalSales> _salesData = new List<RegionalSales>()
        {
                new RegionalSales(){ Region = "North", SoldUnits=500, TotalSales=4800, Margin=0.200 },
                new RegionalSales(){ Region = "Central", SoldUnits=900, TotalSales=7330, Margin=0.333 },
                new RegionalSales(){ Region = "South", SoldUnits=400, TotalSales=3700, Margin=0.150 },
                new RegionalSales(){ Region = "East", SoldUnits=350, TotalSales=4400, Margin=0.102 },
                new RegionalSales(){ Region = "West", SoldUnits=700, TotalSales=6900, Margin=0.218 },
                new RegionalSales(){ Region = "Stockholm", SoldUnits=1200, TotalSales=8250, Margin=0.350 }
        };

        public static ExcelPackage CreateWorkbook(eChartType? chartType, ePresetChartStyleMultiSeries chartStyle)
        {
            var package = new ExcelPackage();
            var sheet = package.Workbook.Worksheets.Add("Html export with svg chart");

            var range = sheet.Cells["A1"].LoadFromCollection(_salesData, true, TableStyles.Dark3);
            sheet.Cells["B2:C7"].Style.Numberformat.Format = "#,##0";
            sheet.Cells["D2:D7"].Style.Numberformat.Format = "#,##0.00%";
            ExcelChart chart;
            switch (chartType)
            {
                case eChartType.LineMarkers:
                    chart = sheet.Drawings.AddChart("RegionalSalesChart", eChartType.LineMarkers);
                    chart.Series.Add(sheet.Cells["D2:D7"], sheet.Cells["A2:A7"]);
                    break;
                case eChartType.ColumnClustered:
                    chart = sheet.Drawings.AddChart("RegionalSalesChart", eChartType.ColumnClustered);
                    chart.Series.Add(sheet.Cells["B2:B7"], sheet.Cells["A2:A7"]);
                    chart.Series.Add(sheet.Cells["C2:C7"], sheet.Cells["A2:A7"]);
                    break;
                case eChartType.BarClustered:
                    chart = sheet.Drawings.AddChart("RegionalSalesChart", eChartType.BarClustered);
                    chart.Series.Add(sheet.Cells["B2:B7"], sheet.Cells["A2:A7"]);
                    chart.Series.Add(sheet.Cells["C2:C7"], sheet.Cells["A2:A7"]);
                    break;
                case eChartType.PieExploded:
                    chart = sheet.Drawings.AddChart("RegionalSalesChart", eChartType.PieExploded);
                    chart.Series.Add(sheet.Cells["D2:D7"], sheet.Cells["A2:A7"]);
                    var pieChart = chart as ExcelPieChart;
                    chart.StyleManager.SetChartStyle(chartStyle);
                    pieChart.DataLabel.ShowPercent = true;
                    pieChart.DataLabel.Border.Fill.Style = eFillStyle.SolidFill;
                    pieChart.DataLabel.Border.Fill.Color = Color.Black;
                    pieChart.DataLabel.Fill.Style = eFillStyle.SolidFill;
                    pieChart.DataLabel.Fill.Color = Color.LightCoral;
                    chart.SetPosition(2, 0, 5, 0);
                    chart.SetSize(1100, 300);
                    return package;
                    break;
                default:
                    chart = sheet.Drawings.AddChart("RegionalSalesChart", eChartType.ColumnClustered);
                    chart.Series.Add(sheet.Cells["B2:B7"], sheet.Cells["A2:A7"]);
                    chart.Series.Add(sheet.Cells["C2:C7"], sheet.Cells["A2:A7"]);
                    var lineChartType = chart.PlotArea.ChartTypes.Add(eChartType.Line);

                    lineChartType.UseSecondaryAxis = true;
                    lineChartType.Series.Add(sheet.Cells["D2:D7"], sheet.Cells["A2:A7"]);
                    break;

            }

            chart.StyleManager.SetChartStyle(chartStyle);
            chart.SetPosition(2, 0, 5, 0);
            chart.SetSize(1100, 400);

            return package;
        }

        [TestMethod]
        public void PieChartPercentDatalabelsSumTo100()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");

            using (var p = CreateWorkbook(eChartType.PieExploded, ePresetChartStyleMultiSeries.PieChartStyle2))
            {
                var svg = p.Workbook.Worksheets[0].Drawings[0].ToSvg();
                var matches = System.Text.RegularExpressions.Regex.Matches(svg, @">(\d+)%<");
                var percents = matches.Cast<System.Text.RegularExpressions.Match>().Select(m => int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture)).ToArray();

                CollectionAssert.AreEqual(new[] { 15, 25, 11, 7, 16, 26 }, percents);
                Assert.AreEqual(100, percents.Sum());
            }

            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("ThreeEqual");
                ws.Cells["A1"].Value = "A";
                ws.Cells["A2"].Value = "B";
                ws.Cells["A3"].Value = "C";
                ws.Cells["B1"].Value = 1;
                ws.Cells["B2"].Value = 1;
                ws.Cells["B3"].Value = 1;

                var pie = ws.Drawings.AddPieChart("PieThreeEqual", ePieChartType.Pie);
                pie.Series.Add(ws.Cells["B1:B3"], ws.Cells["A1:A3"]);
                pie.DataLabel.ShowPercent = true;

                var svg = pie.ToSvg();
                var matches = System.Text.RegularExpressions.Regex.Matches(svg, @">(\d+)%<");
                var percents = matches.Cast<System.Text.RegularExpressions.Match>().Select(m => int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture)).ToArray();

                CollectionAssert.AreEqual(new[] { 34, 33, 33 }, percents);
                Assert.AreEqual(100, percents.Sum());
            }
        }

        [TestMethod]
        public void PieChartPercentDatalabelsMatchExcelCases()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            var prevCulture = System.Threading.Thread.CurrentThread.CurrentCulture;
            System.Threading.Thread.CurrentThread.CurrentCulture = CultureInfo.InvariantCulture;
            try
            {
                string[] RenderPieLabels(double[] values, string seriesFormat, int? customLabelIndex = null, string customLabelFormat = null)
                {
                    using (var p = new ExcelPackage())
                    {
                        var ws = p.Workbook.Worksheets.Add("Pie");
                        for (int i = 0; i < values.Length; i++)
                        {
                            ws.Cells[i + 1, 1].Value = $"Item {i + 1}";
                            ws.Cells[i + 1, 2].Value = values[i];
                        }

                        var pie = ws.Drawings.AddPieChart("PieChart", ePieChartType.Pie);
                        var serie = pie.Series.Add(ws.Cells[1, 2, values.Length, 2], ws.Cells[1, 1, values.Length, 1]);
                        serie.DataLabel.ShowPercent = true;
                        if (seriesFormat != null)
                        {
                            serie.DataLabel.Format = seriesFormat;
                        }
                        if (customLabelIndex.HasValue)
                        {
                            var lbl = serie.DataLabel.DataLabels.Add(customLabelIndex.Value);
                            lbl.ShowValue = false;
                            lbl.ShowPercent = true;
                            lbl.Format = customLabelFormat;
                        }

                        var svg = pie.ToSvg();
                        var matches = System.Text.RegularExpressions.Regex.Matches(svg, @">([0-9.]+%)<");
                        return matches.Cast<System.Text.RegularExpressions.Match>().Select(m => m.Groups[1].Value).ToArray();
                    }
                }

                CollectionAssert.AreEqual(
                    new[] { "7%", "23%", "8%", "21%", "13%", "21%", "7%" },
                    RenderPieLabels(new double[] { 3060, 9208, 3119, 8466, 5135, 8322, 3046 }, "0%"));

                CollectionAssert.AreEqual(
                    new[] { "34%", "33%", "33%" },
                    RenderPieLabels(new double[] { 1, 1, 1 }, "0%"));

                CollectionAssert.AreEqual(
                    new[] { "16%", "16%", "17%", "17%", "17%", "17%" },
                    RenderPieLabels(new double[] { 1, 1, 1, 1, 1, 1 }, "0%"));

                CollectionAssert.AreEqual(
                    new[] { "48%", "3%", "49%" },
                    RenderPieLabels(new double[] { 485, 29, 486 }, "0%"));

                CollectionAssert.AreEqual(
                    new[] { "0%", "1%", "33%", "33%", "33%" },
                    RenderPieLabels(new double[] { 0, 4, 332, 332, 332 }, "0%"));

                CollectionAssert.AreEqual(
                    new[] { "7.6%", "22.8%", "7.7%", "21.0%", "12.7%", "20.6%", "7.5%" },
                    RenderPieLabels(new double[] { 3060, 9208, 3119, 8466, 5135, 8322, 3046 }, "0.0%"));

                Assert.AreEqual(
                    "34%, 33%, 33.33%",
                    string.Join(", ", RenderPieLabels(new double[] { 1, 1, 1 }, "0%", 2, "0.00%")));

                Assert.AreEqual(
                    "33.33%, 33%, 33%",
                    string.Join(", ", RenderPieLabels(new double[] { 1, 1, 1 }, "0%", 0, "0.00%")));
            }
            finally
            {
                System.Threading.Thread.CurrentThread.CurrentCulture = prevCulture;
            }
        }

    }
}
