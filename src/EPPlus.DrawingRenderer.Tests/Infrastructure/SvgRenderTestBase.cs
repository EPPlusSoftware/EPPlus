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
using System.Drawing;
using System.Globalization;
using System.Xml.Linq;
using EPPlus.DrawingRenderer.Svg;
using EPPlus.Fonts.OpenType;
using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;

namespace EPPlus.DrawingRenderer.Tests
{
    /// <summary>
    /// Base class for tests that build drawings in code, render them and validate the svg.
    /// Needs no workbooks on disk and no installed fonts, so the tests run on the build server.
    /// </summary>
    public abstract class SvgRenderTestBase : FontTestBase
    {
        [TestInitialize]
        public void InitializeLicense()
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
        }

        /// <summary>
        /// A package that measures text with the test fonts only.
        /// </summary>
        protected static ExcelPackage CreatePackage()
        {
            var p = new ExcelPackage();
            p.Workbook.UseFontEngine(new OpenTypeFontEngine(cfg =>
            {
                cfg.FontDirectories.Add(FontFolder);
                cfg.SearchSystemDirectories = false;
            }));
            return p;
        }

        /// <summary>
        /// Options that make the output repeatable: fixed id prefix and no embedded fonts.
        /// </summary>
        protected static void DeterministicOptions(SvgRenderOptions o)
        {
            o.IdPrefix = "t";
            o.EmbedFonts = false;
        }

        /// <summary>
        /// Validates the svg (see <see cref="SvgAssert.IsValid"/>) and checks that no coordinate is far outside the viewBox.
        /// </summary>
        protected static XDocument AssertValidSvg(string svg, string context)
        {
            var doc = SvgAssert.IsValid(svg, context);
            var viewBox = SvgAssert.GetViewBox(doc, context);
            // Generous: callouts, shadows and glow reach outside the drawing, but not 20 times its size.
            var limit = 20 * Math.Max(Math.Max(viewBox.Width, viewBox.Height), Math.Max(Math.Abs(viewBox.X), Math.Abs(viewBox.Y))) + 1000;
            SvgAssert.CoordinatesWithin(doc, limit, context);
            return doc;
        }

        static readonly System.Text.RegularExpressions.Regex _translate =
            new System.Text.RegularExpressions.Regex(@"translate\(\s*(-?[\d.]+)[\s,]+(-?[\d.]+)\s*\)");

        /// <summary>
        /// Asserts that every axis group (data-name Axis_0, Axis_1...) starts inside the viewBox.
        /// An axis placed outside the chart hides its line and labels.
        /// </summary>
        protected static void AssertAxesInsideChart(XDocument doc, string context)
        {
            var viewBox = SvgAssert.GetViewBox(doc, context);
            foreach (var g in SvgAssert.Elements(doc, "g"))
            {
                var name = (string?)g.Attribute("data-name");
                if (name == null || !System.Text.RegularExpressions.Regex.IsMatch(name, @"^Axis_\d+$")) continue;
                var m = _translate.Match((string?)g.Attribute("transform") ?? "");
                if (!m.Success) continue;
                var x = double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
                var y = double.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
                Assert.IsTrue(x >= viewBox.X - 1 && x <= viewBox.X + viewBox.Width + 1 && y >= viewBox.Y - 1 && y <= viewBox.Y + viewBox.Height + 1,
                    $"[{context}] {name} is placed at ({x}, {y}), outside the chart ({viewBox.Width} x {viewBox.Height}).");
            }
        }

        /// <summary>
        /// Adds a shape with a text run in Roboto from the test fonts.
        /// </summary>
        protected static ExcelShape AddShape(ExcelWorksheet ws, eShapeStyle style, string text = "Shape text")
        {
            var shape = ws.Drawings.AddShape("Shape" + (ws.Drawings.Count + 1), style);
            shape.SetPosition(1, 0, 1, 0);
            shape.SetSize(240, 160);
            shape.TextBody.Paragraphs.Add(text).TextRuns[0].SetFromFont("Roboto", 11);
            return shape;
        }

        /// <summary>
        /// Gives the shape a gradient fill, a border, an outer shadow and a glow, to exercise defs, filters and overflow.
        /// </summary>
        protected static void ApplyRichStyle(ExcelShape shape)
        {
            shape.Fill.Style = eFillStyle.GradientFill;
            shape.Fill.GradientFill.Colors.AddRgb(0, Color.SteelBlue);
            shape.Fill.GradientFill.Colors.AddRgb(100, Color.White);
            shape.Border.Fill.Color = Color.DarkSlateGray;
            shape.Border.Width = 2;
            shape.Effect.SetPresetShadow(ePresetExcelShadowType.OuterBottomRight);
            shape.Effect.SetPresetGlow(ePresetExcelGlowType.Accent1_5Pt);
        }

        /// <summary>
        /// The kind of data written by <see cref="WriteChartData"/>.
        /// </summary>
        public enum ChartData
        {
            /// <summary>Two series of positive integers over four text categories.</summary>
            Normal,
            /// <summary>Positive, negative and zero values.</summary>
            Negative,
            /// <summary>All values are zero.</summary>
            AllZero,
            /// <summary>One category only.</summary>
            SinglePoint,
            /// <summary>The value cells are empty.</summary>
            Empty,
            /// <summary>Numbers with decimals and large magnitudes.</summary>
            Decimals,
            /// <summary>All values are negative. The category axis crosses the value axis at its top.</summary>
            AllNegative
        }

        /// <summary>
        /// Writes categories in column A and two series in columns B and C, from row 2, and returns the number of data rows.
        /// </summary>
        protected static int WriteChartData(ExcelWorksheet ws, ChartData data)
        {
            ws.Cells["A1"].Value = "Category";
            ws.Cells["B1"].Value = "Series 1";
            ws.Cells["C1"].Value = "Series 2";
            object?[][] rows;
            switch (data)
            {
                case ChartData.Negative:
                    rows = new[] { new object?[] { "Q1", 12d, -8d }, new object?[] { "Q2", -20d, 0d }, new object?[] { "Q3", 0d, 15d }, new object?[] { "Q4", 31d, -2d } };
                    break;
                case ChartData.AllZero:
                    rows = new[] { new object?[] { "Q1", 0d, 0d }, new object?[] { "Q2", 0d, 0d }, new object?[] { "Q3", 0d, 0d }, new object?[] { "Q4", 0d, 0d } };
                    break;
                case ChartData.SinglePoint:
                    rows = new[] { new object?[] { "Q1", 42d, 17d } };
                    break;
                case ChartData.Empty:
                    rows = new[] { new object?[] { "Q1", null, null }, new object?[] { "Q2", null, null }, new object?[] { "Q3", null, null } };
                    break;
                case ChartData.AllNegative:
                    rows = new[] { new object?[] { "Q1", -45d, -25d }, new object?[] { "Q2", -12d, -40d }, new object?[] { "Q3", -30d, -15d }, new object?[] { "Q4", -20d, -35d } };
                    break;
                case ChartData.Decimals:
                    rows = new[] { new object?[] { "Q1", 0.125d, 1234567.5d }, new object?[] { "Q2", 0.5d, 2345678.25d }, new object?[] { "Q3", 0.0625d, 987654.75d }, new object?[] { "Q4", 0.333d, 1500000d } };
                    break;
                default:
                    rows = new[] { new object?[] { "Q1", 12d, 30d }, new object?[] { "Q2", 31d, 25d }, new object?[] { "Q3", 27d, 40d }, new object?[] { "Q4", 45d, 35d } };
                    break;
            }
            for (int r = 0; r < rows.Length; r++)
            {
                for (int c = 0; c < 3; c++)
                {
                    ws.Cells[r + 2, c + 1].Value = rows[r][c];
                }
            }
            return rows.Length;
        }

        /// <summary>
        /// Adds a chart of the given type with a title and the two series written by <see cref="WriteChartData"/>.
        /// Returns null if EPPlus cannot create the chart type this way (for example stock charts, which need their own Add method).
        /// </summary>
        protected static ExcelChart? TryAddChart(ExcelWorksheet ws, eChartType type, int rowCount, out string? error)
        {
            error = null;
            try
            {
                var chart = ws.Drawings.AddChart("Chart" + (ws.Drawings.Count + 1), type);
                var last = rowCount + 1;
                chart.Series.Add(ws.Cells[2, 2, last, 2], ws.Cells[2, 1, last, 1]).Header = "Series 1";
                chart.Series.Add(ws.Cells[2, 3, last, 3], ws.Cells[2, 1, last, 1]).Header = "Series 2";
                chart.Title.Text = "Chart title";
                chart.SetPosition(1, 0, 5, 0);
                chart.SetSize(480, 300);
                return chart;
            }
            catch (Exception ex)
            {
                error = ex.GetType().Name + ": " + ex.Message;
                return null;
            }
        }

        /// <summary>
        /// Runs <paramref name="render"/> with the current culture and UI culture set to <paramref name="cultureName"/>.
        /// </summary>
        protected static T InCulture<T>(string cultureName, Func<T> render)
        {
            var thread = Thread.CurrentThread;
            var culture = thread.CurrentCulture;
            var uiCulture = thread.CurrentUICulture;
            try
            {
                var c = cultureName.Length == 0 ? CultureInfo.InvariantCulture : new CultureInfo(cultureName);
                thread.CurrentCulture = c;
                thread.CurrentUICulture = c;
                return render();
            }
            finally
            {
                thread.CurrentCulture = culture;
                thread.CurrentUICulture = uiCulture;
            }
        }
    }
}
