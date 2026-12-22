/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  22/12/2026         EPPlus Software AB           Calibration workbook for plot area and legend margins
 *************************************************************************************************/
using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Drawing.Chart.Style;

namespace EPPlus.DrawingRenderer.Tests.Chart
{
    /// <summary>
    /// Builds the LegendGap calibration charts with EPPlus, to compare Excel's and EPPlus' plot area and legend placement
    /// on charts made by EPPlus. The same charts made by another tool (no chart style part, 10pt text) are in SvgRenderer-AxisUnitCalibration.xlsx.
    /// The LongNames sheet varies the length of the first series name, to find out how the legend width and position depend on the legend text.
    /// Its axis and legend text is Calibri 10pt, which EPPlus does not substitute.
    /// Writes LegendGap_EPPlus.xlsx and the EPPlus svg of each chart to svg\LegendGap_EPPlus\{sheet}\Chart n.svg in the test output folder.
    /// Export each sheet from Excel to one svg (select all charts, Save as Picture) to compare.
    /// </summary>
    [TestClass]
    public class LegendGapCalibrationTests : TestBase
    {
        private enum StyleKind
        {
            /// <summary>The style EPPlus gives a new chart.</summary>
            EPPlusDefault,
            /// <summary>The style Excel gives a new chart (style 201 for columns, 216 for bars, 297 for stacked bars).</summary>
            ExcelDefault,
            /// <summary>The EPPlus style with Calibri 10pt text and series names of different length.</summary>
            LongNames
        }

        private static readonly (eBarChartType Type, int Width, bool Legend)[] _cases =
        {
            (eBarChartType.BarClustered, 400, true),
            (eBarChartType.BarClustered, 600, true),
            (eBarChartType.BarClustered, 800, true),
            (eBarChartType.BarStacked, 600, true),
            (eBarChartType.ColumnClustered, 400, true),
            (eBarChartType.ColumnClustered, 600, true),
            (eBarChartType.ColumnClustered, 800, true),
            (eBarChartType.BarClustered, 400, false),
            (eBarChartType.BarClustered, 600, false),
        };

        private static readonly (eBarChartType Type, int Width, string Name1)[] _longNameCases =
        {
            (eBarChartType.BarClustered, 600, "Series 1"),
            (eBarChartType.BarClustered, 600, "Series 1 longer"),
            (eBarChartType.BarClustered, 600, "Series 1 with a longer name"),
            (eBarChartType.BarClustered, 600, "Series 1 with a much longer name than the other"),
            (eBarChartType.BarClustered, 400, "Series 1 with a much longer name than the other"),
            (eBarChartType.BarClustered, 800, "Series 1 with a longer name"),
            (eBarChartType.ColumnClustered, 600, "Series 1 with a longer name"),
        };

        private const int ChartHeight = 260;

        [TestMethod]
        [Ignore("Creates the calibration workbook for comparing with Excel by hand. The results are checked by LegendLayoutSvgTests.")]
        public void CreateLegendGapCalibrationWorkbook()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = OpenPackage("LegendGap_EPPlus.xlsx", true))
            {
                foreach (var style in new[] { StyleKind.EPPlusDefault, StyleKind.ExcelDefault })
                {
                    var ws = p.Workbook.Worksheets.Add(style.ToString());
                    WriteData(ws);
                    for (int i = 0; i < _cases.Length; i++)
                    {
                        var c = _cases[i];
                        var chart = AddChart(ws, i, c.Type, c.Width, "Series 1", $"{c.Type}, {(c.Legend ? "legend right" : "no legend")}");
                        if (style == StyleKind.ExcelDefault)
                        {
                            chart.StyleManager.SetChartStyle(GetExcelDefaultStyle(c.Type));
                        }
                        if (!c.Legend)
                        {
                            chart.Legend.Remove();
                        }
                    }
                    SaveSvgs(ws);
                }

                var wsLong = p.Workbook.Worksheets.Add(StyleKind.LongNames.ToString());
                WriteData(wsLong);
                for (int i = 0; i < _longNameCases.Length; i++)
                {
                    var c = _longNameCases[i];
                    var chart = AddChart(wsLong, i, c.Type, c.Width, c.Name1, $"{c.Type}, legend right, first series \"{c.Name1}\"");
                    chart.XAxis.Font.SetFromFont("Calibri", 10);
                    chart.YAxis.Font.SetFromFont("Calibri", 10);
                    chart.Legend.Font.SetFromFont("Calibri", 10);
                }
                SaveSvgs(wsLong);
                SaveAndCleanup(p);
            }
        }

        private static ExcelBarChart AddChart(ExcelWorksheet ws, int index, eBarChartType type, int width, string name1, string description)
        {
            var chart = ws.Drawings.AddBarChart($"Chart {index + 1}", type);
            chart.Series.Add(ws.Cells["B2:B5"], ws.Cells["A2:A5"]).Header = name1;
            chart.Series.Add(ws.Cells["C2:C5"], ws.Cells["A2:A5"]).Header = "Series 2";
            chart.Legend.Position = eLegendPosition.Right;
            ws.Cells[2 + index * 15, 5].Value = $"Chart {index + 1}: {description}, {width} x {ChartHeight} px";
            chart.SetPosition(2 + index * 15, 0, 4, 0);
            chart.SetSize(width, ChartHeight);
            return chart;
        }

        private void SaveSvgs(ExcelWorksheet ws)
        {
            foreach (ExcelDrawing d in ws.Drawings)
            {
                SaveTextFileToWorkbook($"svg\\LegendGap_EPPlus\\{ws.Name}\\{d.Name}.svg", d.ToSvg());
            }
        }

        private static void WriteData(ExcelWorksheet ws)
        {
            ws.Cells["A1"].Value = "Category";
            ws.Cells["B1"].Value = "Series 1";
            ws.Cells["C1"].Value = "Series 2";
            var cats = new[] { "A", "B", "C", "D" };
            var s1 = new[] { 12d, 31d, 27d, 45d };
            var s2 = new[] { 30d, 25d, 40d, 35d };
            for (int r = 0; r < cats.Length; r++)
            {
                ws.Cells[r + 2, 1].Value = cats[r];
                ws.Cells[r + 2, 2].Value = s1[r];
                ws.Cells[r + 2, 3].Value = s2[r];
            }
        }

        private static ePresetChartStyle GetExcelDefaultStyle(eBarChartType type)
        {
            switch (type)
            {
                case eBarChartType.BarClustered:
                    return ePresetChartStyle.BarChartStyle1;
                case eBarChartType.BarStacked:
                    return ePresetChartStyle.StackedBarChartStyle1;
                default:
                    return ePresetChartStyle.ColumnChartStyle1;
            }
        }
    }
}
