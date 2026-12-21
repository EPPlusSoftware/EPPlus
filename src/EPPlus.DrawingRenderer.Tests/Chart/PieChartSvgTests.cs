/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  21/12/2026         EPPlus Software AB           Pie chart edge cases
 *************************************************************************************************/
using OfficeOpenXml.Drawing.Chart;

namespace EPPlus.DrawingRenderer.Tests.Chart
{
    /// <summary>
    /// Pie chart behaviour compared with Excel. See SvgRenderer-EdgeCases.xlsx, sheet Pie_Negative.
    /// </summary>
    [TestClass]
    public class PieChartSvgTests : SvgRenderTestBase
    {
        /// <summary>
        /// Excel sizes pie slices by the absolute value: 12, -20, 27, 45 gives the slices 12, 20, 27 and 45 of 104.
        /// Without data labels the chart must be identical to the chart of the absolute values.
        /// </summary>
        [TestMethod]
        [DataRow(eChartType.Pie)]
        [DataRow(eChartType.PieExploded)]
        public void Pie_NegativeValue_IsDrawnAsAbsoluteValue(eChartType type)
        {
            var withNegative = RenderPie(type, new[] { 12d, -20d, 27d, 45d });
            var withAbsolute = RenderPie(type, new[] { 12d, 20d, 27d, 45d });

            AssertValidSvg(withNegative, type + " with negative value");
            SvgAssert.AreIdentical(withAbsolute, withNegative, type + ": negative value vs absolute value");
        }

        private static string RenderPie(eChartType type, double[] values)
        {
            using (var p = CreatePackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ws.Cells["A1"].Value = "Category";
                ws.Cells["B1"].Value = "Series 1";
                for (int i = 0; i < values.Length; i++)
                {
                    ws.Cells[i + 2, 1].Value = "Q" + (i + 1);
                    ws.Cells[i + 2, 2].Value = values[i];
                }
                var chart = ws.Drawings.AddChart("Chart1", type);
                chart.Series.Add(ws.Cells[2, 2, values.Length + 1, 2], ws.Cells[2, 1, values.Length + 1, 1]).Header = "Series 1";
                chart.Title.Text = "Pie chart";
                chart.SetPosition(1, 0, 4, 0);
                chart.SetSize(480, 300);
                return chart.ToSvg(DeterministicOptions);
            }
        }
    }
}
