using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;

namespace EPPlus.Export.ImageRenderer.Tests.Chart
{
    [TestClass]
    public class BarChartTests : TestBase
    {
        [TestMethod]
        public void GenerateSvgForBarCharts1()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("BarChartForSvg.xlsx"))
            {
                var ws = p.Workbook.Worksheets[0];

                //var ix = 2;
                //var c = ws.Drawings[ix];
                //var svg = c.ToSvg();
                //SaveTextFileToWorkbook($"svg\\ChartForSvg_ind{ix++}.svg", svg);

                var ix = 0;
                foreach (ExcelChart c in ws.Drawings)
                {
                    var svg = c.ToSvg(/*x => { x.Size.Width = 100; x.Size.Height = 100; }*/);
                    SaveTextFileToWorkbook($"svg\\BarChartForSvg_sheet1_{ix++}.svg", svg);
                }
            }
        }
        [TestMethod]
        public void GenerateSvgForBarCharts2()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("BarChartForSvg.xlsx"))
            {
                var ws = p.Workbook.Worksheets[1];
                var ix = 0;
                foreach (ExcelChart c in ws.Drawings)
                {
                    var svg = c.ToSvg();
                    SaveTextFileToWorkbook($"svg\\BarChartForSvg_sheet2_{ix++}.svg", svg);
                }
            }
        }

        [TestMethod]
        public void DatalabelBarCharts()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("BarChartForSvgDatalabelsBasic.xlsx"))
            {
                var ws = p.Workbook.Worksheets[0];
                var drawings = ws.Drawings;
                var ix = 0;

                for (int i = ix; i < drawings.Count; i++)
                {
                    var svg = drawings[i].ToSvg();
                    SaveTextFileToWorkbook($"svg\\BarChartDataLabels{ix++}.svg", svg);
                }
            }
        }


        [TestMethod]
        public void NegativeDatalabelBarCharts()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("NegativeDatalabels.xlsx"))
            {
                var ws = p.Workbook.Worksheets[0];
                var drawings = ws.Drawings;
                var ix = 0;

                for (int i = ix; i < drawings.Count; i++)
                {
                    var svg = drawings[i].ToSvg();
                    SaveTextFileToWorkbook($"svg\\NegativeLabels{ix++}.svg", svg);
                }
            }
        }

        [TestMethod]
        public void ReadTitleAxisCase()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("removedTitleTopPlacedAxis.xlsx"))
            {
                var ws = p.Workbook.Worksheets[0];

                for (int i = 0; i < ws.Drawings.Count; i++)
                {
                    var c = ws.Drawings[i];
                    var svg = c.ToSvg();
                    SaveTextFileToWorkbook($"svg\\removedTitleTopPlacedAxis{i}.svg", svg);
                }
            }
        }


        [TestMethod]
        public void GenerateTitleAxisCase()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenPackage("removedTitleTopPlacedAxis_Generated.xlsx", true))
            {
                var ws = p.Workbook.Worksheets.Add("ws1");

                var lineChart = ws.Drawings.AddLineChart("MyLineChart", eLineChartType.Line);

                var months = new List<string> { "Jan", "Feb", "Mar", "Apr", "May" };
                var values = new List<double> { 50, 20, 70, 80, 10 };

                for(int i = 0; i< months.Count(); i++)
                {
                    ws.Cells[i + 1, 1].Value = months[i];
                    ws.Cells[i + 1, 2].Value = values[i];
                }

                var range = ws.Cells["A1:B5"];

                lineChart.Series.Add(range.TakeSingleColumn(1), range.TakeSingleColumn(0));

                lineChart.Axis[0].Title.Text = "";
                lineChart.Axis[0].Title.Font.Size = 24;
                lineChart.Axis[0].LabelPosition = eTickLabelPosition.High;

                for (int i = 0; i < ws.Drawings.Count; i++)
                {
                    var c = ws.Drawings[i];
                    var svg = c.ToSvg();
                    SaveTextFileToWorkbook($"svg\\removedTitleTopPlacedAxis{i}.svg", svg);
                }

                SaveAndCleanup(p);
            }
        }

        [TestMethod]
        public void GenerateEPPlusBarCharts()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenTemplatePackage("SvgDatapoints.xlsx"))
            {
                var ws = p.Workbook.Worksheets[0];

                for (int i = 0; i < ws.Drawings.Count; i++)
                {
                    var c = ws.Drawings[i];
                    var svg = c.ToSvg();
                    SaveTextFileToWorkbook($"svg\\HorizontalAxisChartForSvg{i}.svg", svg);
                }
            }
        }

    }
}
