/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  21/12/2026         EPPlus Software AB           Svg output validation for tests
 *************************************************************************************************/
using OfficeOpenXml.Drawing.Chart;

namespace EPPlus.DrawingRenderer.Tests.Chart
{
    /// <summary>
    /// Renders every chart type, and the main chart types with awkward data, and validates the svg.
    /// Chart types without svg support must throw <see cref="NotSupportedException"/>.
    /// Chart types that EPPlus cannot create with AddChart and two series (stock charts, for example) are Inconclusive.
    /// </summary>
    [TestClass]
    public class AllChartTypesSvgTests : SvgRenderTestBase
    {
        public static IEnumerable<object[]> ChartTypes
        {
            get
            {
                return Enum.GetValues(typeof(eChartType)).Cast<eChartType>().Distinct().Select(t => new object[] { t });
            }
        }

        public static IEnumerable<object[]> EdgeCases
        {
            get
            {
                var types = new[] { eChartType.ColumnClustered, eChartType.BarStacked, eChartType.LineMarkers, eChartType.Area, eChartType.Pie, eChartType.Doughnut, eChartType.XYScatterLines };
                var data = new[] { ChartData.Negative, ChartData.AllNegative, ChartData.AllZero, ChartData.SinglePoint, ChartData.Empty, ChartData.Decimals };
                return from t in types from d in data select new object[] { t, d };
            }
        }

        [TestMethod]
        [DynamicData(nameof(ChartTypes))]
        public void ChartType_RendersValidSvgOrIsNotSupported(eChartType type)
        {
            RenderAndValidate(type, ChartData.Normal);
        }

        [TestMethod]
        [DynamicData(nameof(EdgeCases))]
        public void ChartType_WithEdgeCaseData_RendersValidSvg(eChartType type, ChartData data)
        {
            RenderAndValidate(type, data);
        }

        [TestMethod]
        [DynamicData(nameof(ChartTypes))]
        public void ChartType_WithoutFallback_RendersOrThrowsNotSupported(eChartType type)
        {
            using (var p = CreatePackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var rows = WriteChartData(ws, ChartData.Normal);
                var chart = TryAddChart(ws, type, rows, out var error);
                if (chart == null)
                {
                    Assert.Inconclusive($"[{type}] could not be created with AddChart: {error}");
                    return;
                }
                string svg;
                try
                {
                    svg = chart.ToSvg(o => { DeterministicOptions(o); o.UseFallbackForUnsupportedChartTypes = false; });
                }
                catch (NotSupportedException)
                {
                    // Expected for types that are rendered as a similar type, and for types without svg support.
                    return;
                }
                AssertValidSvg(svg, type.ToString());
            }
        }

        /// <summary>
        /// A chart without series has no values on its axes. This once wrote NaN for gridlines and tick marks.
        /// Excel draws such a chart blank: no axis lines, tick marks or gridlines.
        /// </summary>
        [TestMethod]
        [DynamicData(nameof(ChartTypes))]
        public void ChartType_WithoutSeries_RendersValidSvgOrIsNotSupported(eChartType type)
        {
            var context = type + "/NoSeries";
            using (var p = CreatePackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ExcelChart chart;
                try
                {
                    chart = ws.Drawings.AddChart("Chart1", type);
                    chart.Title.Text = "Chart title";
                    chart.SetPosition(1, 0, 1, 0);
                    chart.SetSize(480, 300);
                }
                catch (Exception ex)
                {
                    Assert.Inconclusive($"[{context}] could not be created with AddChart: {ex.GetType().Name}: {ex.Message}");
                    return;
                }

                if (!chart.SupportsSvgExport)
                {
                    Assert.ThrowsExactly<NotSupportedException>(() => chart.ToSvg(DeterministicOptions),
                        $"[{context}] SupportsSvgExport is false, so ToSvg should throw NotSupportedException.");
                    return;
                }

                var svg = chart.ToSvg(DeterministicOptions);
                var doc = AssertValidSvg(svg, context);
                Assert.IsFalse(SvgAssert.Elements(doc, "line").Any(),
                    $"[{context}] A chart without series should be blank, but the svg has line elements (axis lines, tick marks or gridlines).");
            }
        }

        private static void RenderAndValidate(eChartType type, ChartData data)
        {
            var context = type + "/" + data;
            using (var p = CreatePackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var rows = WriteChartData(ws, data);
                var chart = TryAddChart(ws, type, rows, out var error);
                if (chart == null)
                {
                    Assert.Inconclusive($"[{context}] could not be created with AddChart: {error}");
                    return;
                }

                if (!chart.SupportsSvgExport)
                {
                    Assert.ThrowsExactly<NotSupportedException>(() => chart.ToSvg(DeterministicOptions),
                        $"[{context}] SupportsSvgExport is false, so ToSvg should throw NotSupportedException.");
                    return;
                }

                var svg = chart.ToSvg(DeterministicOptions);
                var doc = AssertValidSvg(svg, context);
                AssertAxesInsideChart(doc, context);
                Assert.IsTrue(doc.Descendants(SvgAssert.SvgNs + "text").Any(),
                    $"[{context}] The chart has a title but the svg has no text element.");
            }
        }
    }
}
