using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using System.Drawing;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTextContainer
{
    /// <summary>
    /// The charts the layout tests (ChartLayoutTests) and the model and SVG consistency tests are made from.
    /// They cover every place that sets a rotation point: text boxes (titles, axis titles, rotated
    /// axis labels, rotated data labels, trendline labels), rotated and exploded pie charts, and the
    /// counter-rotated data labels inside them, plus rotated shapes with text. (Doughnut charts cannot be rendered to SVG.)
    /// </summary>
    internal static class ChartScenarios
    {
        /// <summary>
        /// Creates the drawing of a scenario: a rotated shape for the scenarios starting with "Shape", otherwise a chart.
        /// </summary>
        internal static ExcelDrawing CreateDrawing(ExcelWorksheet ws, string scenario)
        {
            switch (scenario)
            {
                case "ShapeRotatedText":
                    {
                        var shape = ws.Drawings.AddShape("Shape1", eShapeStyle.RoundRect);
                        shape.SetPosition(1, 0, 1, 0);
                        shape.SetSize(240, 110);
                        shape.Rotation = 30;
                        shape.Text = "Rotated shape with some text";
                        return shape;
                    }
                case "ShapeRotatedArrowText":
                    {
                        var shape = ws.Drawings.AddShape("Shape1", eShapeStyle.RightArrow);
                        shape.SetPosition(1, 0, 1, 0);
                        shape.SetSize(300, 140);
                        shape.Rotation = -65;
                        shape.Text = "Arrow text, a little longer so it wraps";
                        return shape;
                    }
                default:
                    return CreateChart(ws, scenario);
            }
        }

        internal static void FillData(ExcelWorksheet ws)
        {
            ws.Cells["A1"].Value = "Category";
            ws.Cells["B1"].Value = "Value";
            var categories = new[] { "North region", "South region", "East region", "West region", "Central region" };
            var values = new[] { 3d, 5d, 7d, 9d, 4d };
            for (int i = 0; i < categories.Length; i++)
            {
                ws.Cells[i + 2, 1].Value = categories[i];
                ws.Cells[i + 2, 2].Value = values[i];
            }
        }

        /// <summary>
        /// A pie whose first two labels are moved away from their slices (manual layout), so leader lines are drawn to them.
        /// With a first slice angle the labels are also counter-rotated.
        /// The leader lines end at the middle of their slices' arcs (checked by PieLeaderLines_EndAtTheOuterEdgeOfTheirSlices).
        /// </summary>
        static ExcelChart AddPieWithMovedLabels(ExcelWorksheet ws, int firstSliceAngle)
        {
            var chart = ws.Drawings.AddPieChart("Chart1", ePieChartType.Pie);
            Setup(chart);
            chart.FirstSliceAngle = firstSliceAngle;
            var dataLabel = chart.Series[0].DataLabel;
            dataLabel.ShowValue = true;
            dataLabel.ShowCategory = true;
            dataLabel.ShowLeaderLines = true;
            for (int i = 0; i < 2; i++)
            {
                var item = dataLabel.DataLabels.Add(i);
                item.ShowValue = true;
                item.ShowCategory = true;
                item.ShowLeaderLines = true;
                item.Layout.ManualLayout.Left = i == 0 ? 12 : -15;
                item.Layout.ManualLayout.Top = i == 0 ? -10 : 12;
            }
            return chart;
        }

        internal static ExcelChart CreateChart(ExcelWorksheet ws, string scenario)
        {
            switch (scenario)
            {
                case "ColumnTitles":
                    {
                        var chart = AddColumn(ws);
                        chart.Title.Text = "Sales by region";
                        chart.XAxis.Title.Text = "Category axis";
                        chart.YAxis.Title.Text = "Value axis";
                        chart.YAxis.Title.TextBody.Rotation = -90;
                        return chart;
                    }
                case "ColumnRotatedTitle":
                    {
                        var chart = AddColumn(ws);
                        chart.Title.Text = "Rotated title";
                        chart.Title.TextBody.Rotation = -30;
                        chart.Title.Fill.Style = eFillStyle.SolidFill;
                        chart.Title.Fill.Color = Color.FromArgb(255, 255, 0);
                        return chart;
                    }
                case "ColumnAxisLabelsMinus45":
                    {
                        var chart = AddColumn(ws);
                        chart.XAxis.TextBody.Rotation = -45;
                        return chart;
                    }
                case "ColumnAxisLabels90":
                    {
                        var chart = AddColumn(ws);
                        chart.XAxis.TextBody.Rotation = 90;
                        chart.YAxis.TextBody.Rotation = -90;
                        return chart;
                    }
                case "ColumnAxisLabelsFilled":
                    {
                        var chart = AddColumn(ws);
                        chart.XAxis.TextBody.Rotation = -45;
                        chart.XAxis.Fill.Style = eFillStyle.SolidFill;
                        chart.XAxis.Fill.Color = Color.FromArgb(200, 230, 255);
                        return chart;
                    }
                case "ColumnDataLabels":
                    {
                        var chart = AddColumn(ws);
                        chart.Series[0].DataLabel.ShowValue = true;
                        return chart;
                    }
                case "ColumnDataLabelsRotatedFilled":
                    {
                        var chart = AddColumn(ws);
                        chart.Series[0].DataLabel.ShowValue = true;
                        chart.Series[0].DataLabel.TextBody.Rotation = -45;
                        chart.Series[0].DataLabel.Fill.Style = eFillStyle.SolidFill;
                        chart.Series[0].DataLabel.Fill.Color = Color.FromArgb(255, 255, 0);
                        return chart;
                    }
                case "ColumnDataLabelsRotated90":
                    {
                        var chart = AddColumn(ws);
                        chart.Series[0].DataLabel.ShowValue = true;
                        chart.Series[0].DataLabel.ShowCategory = true;
                        chart.Series[0].DataLabel.TextBody.Rotation = -90;
                        return chart;
                    }
                case "BarDataLabelsRotated":
                    {
                        var chart = ws.Drawings.AddBarChart("Chart1", eBarChartType.BarClustered);
                        Setup(chart);
                        chart.Series[0].DataLabel.ShowValue = true;
                        chart.Series[0].DataLabel.TextBody.Rotation = -45;
                        chart.YAxis.TextBody.Rotation = 30;
                        return chart;
                    }
                case "BarCategoryLabelsMinus45":
                    {
                        //Rotated labels on a vertical (category) axis.
                        var chart = ws.Drawings.AddBarChart("Chart1", eBarChartType.BarClustered);
                        Setup(chart);
                        chart.XAxis.TextBody.Rotation = -45;
                        return chart;
                    }
                case "ColumnValueLabels30":
                    {
                        //Rotated labels on a vertical (value) axis.
                        var chart = AddColumn(ws);
                        chart.YAxis.TextBody.Rotation = 30;
                        return chart;
                    }
                case "LineTrendline":
                    {
                        var chart = ws.Drawings.AddLineChart("Chart1", eLineChartType.Line);
                        Setup(chart);
                        var trendline = chart.Series[0].TrendLines.Add(eTrendLine.Linear);
                        trendline.DisplayEquation = true;
                        trendline.DisplayRSquaredValue = true;
                        return chart;
                    }
                case "PieLabels":
                    {
                        var chart = ws.Drawings.AddPieChart("Chart1", ePieChartType.Pie);
                        Setup(chart);
                        chart.Series[0].DataLabel.ShowPercent = true;
                        chart.Series[0].DataLabel.ShowCategory = true;
                        return chart;
                    }
                case "PieRotatedLabels":
                    {
                        var chart = ws.Drawings.AddPieChart("Chart1", ePieChartType.Pie);
                        Setup(chart);
                        chart.FirstSliceAngle = 60;
                        chart.Series[0].DataLabel.ShowValue = true;
                        chart.Series[0].DataLabel.ShowCategory = true;
                        return chart;
                    }
                case "PieRotatedLabelsRotatedText":
                    {
                        var chart = ws.Drawings.AddPieChart("Chart1", ePieChartType.Pie);
                        Setup(chart);
                        chart.FirstSliceAngle = 60;
                        chart.Series[0].DataLabel.ShowValue = true;
                        chart.Series[0].DataLabel.TextBody.Rotation = -30;
                        return chart;
                    }
                case "PieRotatedExploded":
                    {
                        var chart = ws.Drawings.AddPieChart("Chart1", ePieChartType.Pie);
                        Setup(chart);
                        chart.FirstSliceAngle = 120;
                        chart.Series[0].Explosion = 15;
                        chart.Series[0].DataLabel.ShowValue = true;
                        chart.Series[0].DataLabel.ShowCategory = true;
                        return chart;
                    }
                case "PieLeaderLines":
                    return AddPieWithMovedLabels(ws, 0);
                case "PieRotatedLeaderLines":
                    return AddPieWithMovedLabels(ws, 60);
                default:
                    throw new ArgumentException("Unknown scenario " + scenario, nameof(scenario));
            }
        }

        private static ExcelBarChart AddColumn(ExcelWorksheet ws)
        {
            var chart = ws.Drawings.AddBarChart("Chart1", eBarChartType.ColumnClustered);
            Setup(chart);
            return chart;
        }

        private static void Setup(ExcelChart chart)
        {
            chart.SetPosition(1, 0, 4, 0);
            chart.SetSize(600, 400);
            chart.Series.Add("Sheet1!B2:B6", "Sheet1!A2:A6");
            chart.Legend.Remove();
        }
    }
}
