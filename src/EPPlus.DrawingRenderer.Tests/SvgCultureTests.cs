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
using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;

namespace EPPlus.DrawingRenderer.Tests
{
    /// <summary>
    /// The svg must not depend on the current culture. Each drawing is rendered with the invariant culture and with
    /// cultures that write numbers differently (sv-SE: decimal comma, and U+2212 as minus sign on .NET with ICU;
    /// de-DE: decimal comma and dot as group separator), and the outputs must be identical.
    ///
    /// The data avoids decimals in the values shown as text (axis labels, titles), because Excel formats those with the
    /// culture of the reader, so a difference there would not be a renderer bug.
    /// </summary>
    [TestClass]
    public class SvgCultureTests : SvgRenderTestBase
    {
        public static IEnumerable<object[]> Drawings
        {
            get
            {
                var cultures = new[] { "sv-SE", "de-DE" };
                var drawings = new[]
                {
                    "Shape:Rect", "Shape:WedgeRectCallout", "Shape:Arc", "Shape:Star5", "Shape:CurvedRightArrow", "Shape:RoundRect",
                    "Chart:ColumnClustered", "Chart:LineMarkers", "Chart:Pie", "Chart:BarStacked"
                };
                return from d in drawings from c in cultures select new object[] { d, c };
            }
        }

        [TestMethod]
        [DynamicData(nameof(Drawings))]
        public void Svg_IsIdenticalInAllCultures(string drawing, string culture)
        {
            var invariant = InCulture("", () => Render(drawing));
            var other = InCulture(culture, () => Render(drawing));

            AssertValidSvg(other, drawing + " in " + culture);
            SvgAssert.AreIdentical(invariant, other, drawing + ": invariant vs " + culture);
        }

        /// <summary>
        /// Builds the drawing in a new package, so anything that reads the culture while the drawing is created is covered too.
        /// </summary>
        private static string Render(string drawing)
        {
            var parts = drawing.Split(':');
            using (var p = CreatePackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                if (parts[0] == "Shape")
                {
                    var style = (eShapeStyle)Enum.Parse(typeof(eShapeStyle), parts[1]);
                    var shape = AddShape(ws, style, "Culture");
                    ApplyRichStyle(shape);
                    return shape.ToSvg(DeterministicOptions);
                }
                else
                {
                    var type = (eChartType)Enum.Parse(typeof(eChartType), parts[1]);
                    var rows = WriteChartData(ws, ChartData.Normal);
                    var chart = TryAddChart(ws, type, rows, out var error);
                    Assert.IsNotNull(chart, $"[{drawing}] could not be created: {error}");
                    if (!chart!.SupportsSvgExport)
                    {
                        Assert.Inconclusive($"[{drawing}] does not support svg export. Remove it from Drawings or add svg support.");
                    }
                    return chart.ToSvg(DeterministicOptions);
                }
            }
        }
    }
}
