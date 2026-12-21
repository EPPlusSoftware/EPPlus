/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  21/12/2026         EPPlus Software AB           Bar and column chart edge cases
 *************************************************************************************************/
using System.Xml;
using System.Xml.Linq;
using OfficeOpenXml.Drawing.Chart;

namespace EPPlus.DrawingRenderer.Tests.Chart
{
    /// <summary>
    /// Bar and column chart behaviour compared with Excel. See SvgRenderer-EdgeCases.xlsx, sheet AllNegative_Column.
    /// </summary>
    [TestClass]
    public class BarChartSvgTests : SvgRenderTestBase
    {
        /// <summary>
        /// With all values negative the category axis crosses at 0, the top of the value axis.
        /// It was placed at y = plot area width, below the chart, which hid the category labels.
        /// </summary>
        [TestMethod]
        [DataRow(eChartType.ColumnClustered)]
        [DataRow(eChartType.ColumnStacked)]
        [DataRow(eChartType.BarClustered)]
        [DataRow(eChartType.LineMarkers)]
        public void AllNegative_AxesAreInsideTheChart(eChartType type)
        {
            var doc = Render(type, removeInvertIfNegative: false);
            AssertAxesInsideChart(doc, type + "/AllNegative");
        }

        /// <summary>
        /// Excel inverts negative bars (white fill, black border) when a series has no c:invertIfNegative element.
        /// Charts made by other tools, such as openpyxl, often leave it out.
        /// </summary>
        [TestMethod]
        [DataRow(eChartType.ColumnClustered)]
        [DataRow(eChartType.BarClustered)]
        public void MissingInvertIfNegative_NegativeBarsAreInverted(eChartType type)
        {
            var doc = Render(type, removeInvertIfNegative: true);
            Assert.AreEqual(8, CountInvertedBars(doc), $"[{type}] Expected all 8 negative bars to be white with a black border.");
        }

        /// <summary>
        /// EPPlus writes c:invertIfNegative val="0" for the series it creates, so its negative bars keep their colour.
        /// </summary>
        [TestMethod]
        [DataRow(eChartType.ColumnClustered)]
        [DataRow(eChartType.BarClustered)]
        public void EPPlusSeries_NegativeBarsAreNotInverted(eChartType type)
        {
            var doc = Render(type, removeInvertIfNegative: false);
            Assert.AreEqual(0, CountInvertedBars(doc), $"[{type}] Negative bars should keep the series colour.");
        }

        private static int CountInvertedBars(XDocument doc)
        {
            return SvgAssert.Elements(doc, "rect").Count(r =>
                string.Equals((string?)r.Attribute("fill"), "#ffffff", StringComparison.OrdinalIgnoreCase) &&
                string.Equals((string?)r.Attribute("stroke"), "#000000", StringComparison.OrdinalIgnoreCase));
        }

        private static XDocument Render(eChartType type, bool removeInvertIfNegative)
        {
            using (var p = CreatePackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var rows = WriteChartData(ws, ChartData.AllNegative);
                var chart = TryAddChart(ws, type, rows, out var error);
                Assert.IsNotNull(chart, $"[{type}] could not be created: {error}");
                if (removeInvertIfNegative)
                {
                    var ns = new XmlNamespaceManager(chart!.ChartXml.NameTable);
                    ns.AddNamespace("c", "http://schemas.openxmlformats.org/drawingml/2006/chart");
                    foreach (XmlNode n in chart.ChartXml.SelectNodes("//c:invertIfNegative", ns)!.Cast<XmlNode>().ToList())
                    {
                        n.ParentNode!.RemoveChild(n);
                    }
                }
                var svg = chart!.ToSvg(DeterministicOptions);
                return AssertValidSvg(svg, type + "/AllNegative");
            }
        }
    }
}
