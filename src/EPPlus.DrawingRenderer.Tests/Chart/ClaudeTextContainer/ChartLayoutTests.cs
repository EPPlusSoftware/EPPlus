using EPPlus.Fonts.OpenType;
using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using System.Globalization;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTextContainer
{
    /// <summary>
    /// Checks where the charts and shapes of <see cref="ChartScenarios"/> draw things, read from the SVG (see <see cref="SvgDrawing"/>).
    ///
    /// The tests assert relations, not stored coordinates: a label is centred on its column, every axis label spans its tick,
    /// a text box is as wide on both sides of its text, a leader line ends on its slice, a rotated shape is the unrotated shape turned.
    /// Text is measured with the font engine, so a change of font or of how text is measured moves things, but leaves these
    /// relations true; only a real layout change fails them. Where a relation needs a distance from text, it uses a share of the
    /// font size or compares labels with each other (they all use the same font), never a number that depends on the font.
    ///
    /// Text is measured only with the fonts in TestFonts, and the theme font is Roboto (see <see cref="RenderSvg"/>),
    /// so the results do not depend on the fonts installed on the machine.
    /// </summary>
    [TestClass]
    public class ChartLayoutTests : FontTestBase
    {
        /// <summary>
        /// How far labels that should line up may differ, in pixels.
        /// </summary>
        const double AlignTolerance = 0.5;

        /// <summary>
        /// How far points that should be the same may differ, in pixels.
        /// </summary>
        const double PointTolerance = 0.05;

        #region Rendering
        internal static string RenderSvg(string scenario, Action<ExcelDrawing> modify = null)
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = new ExcelPackage())
            {
                //Only the fonts in TestFonts, so what is measured is the same on every machine.
                //A new engine per package: disposing a RenderContext disposes its engine.
                p.Workbook.UseFontEngine(new OpenTypeFontEngine(cfg =>
                {
                    cfg.FontDirectories.Add(FontFolder);
                    cfg.SearchSystemDirectories = false;
                }));

                //Charts and shapes take their text font from the theme (Aptos Narrow by default), which is not in TestFonts.
                if (p.Workbook.ThemeManager.CurrentTheme == null)
                {
                    p.Workbook.ThemeManager.CreateDefaultTheme();
                }
                var fonts = p.Workbook.ThemeManager.CurrentTheme.FontScheme;
                fonts.MinorFont.SetLatinFont("Roboto");
                fonts.MajorFont.SetLatinFont("Roboto");

                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ChartScenarios.FillData(ws);
                var drawing = ChartScenarios.CreateDrawing(ws, scenario);
                modify?.Invoke(drawing);
                return drawing.ToSvg();
            }
        }

        static SvgDrawing Draw(string scenario, Action<ExcelDrawing> modify = null) => new SvgDrawing(RenderSvg(scenario, modify));
        #endregion

        #region The whole chart
        [TestMethod]
        [DataRow("ColumnTitles")]
        [DataRow("ColumnRotatedTitle")]
        [DataRow("ColumnAxisLabelsMinus45")]
        [DataRow("ColumnAxisLabels90")]
        [DataRow("ColumnAxisLabelsFilled")]
        [DataRow("ColumnDataLabels")]
        [DataRow("ColumnDataLabelsRotatedFilled")]
        [DataRow("ColumnDataLabelsRotated90")]
        [DataRow("BarDataLabelsRotated")]
        [DataRow("BarCategoryLabelsMinus45")]
        [DataRow("ColumnValueLabels30")]
        [DataRow("LineTrendline")]
        [DataRow("PieLabels")]
        [DataRow("PieRotatedLabels")]
        [DataRow("PieRotatedLabelsRotatedText")]
        [DataRow("PieRotatedExploded")]
        [DataRow("PieLeaderLines")]
        [DataRow("PieRotatedLeaderLines")]
        public void Everything_IsDrawnInsideTheChartArea(string scenario)
        {
            var d = Draw(scenario);
            var chartArea = d.RectBox("ChartArea");
            var outside = d.Items.Where(i => chartArea.Contains(i.Bounds, 1d) == false).ToList();
            Assert.AreEqual(0, outside.Count, $"Drawn outside the chart area {chartArea}:{Environment.NewLine}{string.Join(Environment.NewLine, outside)}");
        }

        [TestMethod]
        [DataRow("PieLabels")]
        [DataRow("PieRotatedLabels")]
        [DataRow("PieRotatedLabelsRotatedText")]
        [DataRow("PieRotatedExploded")]
        public void PiePaths_HaveNoNumbersAfterClose(string scenario)
        {
            //A close command (Z) takes no coordinates. Browsers stop reading a path at the first error,
            //so numbers after Z draw nothing and would not show anywhere else.
            var svg = RenderSvg(scenario);
            var paths = System.Text.RegularExpressions.Regex.Matches(svg, "<path\\b[^>]*?\\sd=\"([^\"]*)\"");
            Assert.IsTrue(paths.Count > 0, "The chart has no paths");
            foreach (System.Text.RegularExpressions.Match path in paths)
            {
                var d = path.Groups[1].Value;
                Assert.IsFalse(System.Text.RegularExpressions.Regex.IsMatch(d, "[Zz]\\s*[-+.\\d]"), "Numbers after a close command in d=\"" + d + "\"");
            }
        }
        #endregion

        #region Axis labels
        [TestMethod]
        [DataRow("ColumnTitles", 0)]
        [DataRow("ColumnTitles", 1)]
        [DataRow("ColumnAxisLabelsMinus45", 0)]
        [DataRow("ColumnAxisLabels90", 0)]
        [DataRow("ColumnAxisLabels90", 1)]
        [DataRow("ColumnAxisLabelsFilled", 0)]
        [DataRow("ColumnValueLabels30", 1)]
        [DataRow("BarCategoryLabelsMinus45", 0)]
        [DataRow("BarCategoryLabelsMinus45", 1)]
        [DataRow("BarDataLabelsRotated", 1)]
        [DataRow("LineTrendline", 0)]
        public void AxisLabels_SpanTheirPositions_LineUp_AndStayOffThePlotArea(string scenario, int axisIndex)
        {
            var d = Draw(scenario);
            var plot = d.RectBox("PlotArea_Rectangle");
            var labels = d.TextBlocksIn($"Axis_{axisIndex}_Textboxes");
            Assert.IsTrue(labels.Count > 1, "The axis has no labels");
            var centres = labels.Select(l => l.Bounds.Center).ToList();
            var horizontal = centres.Max(c => c.X) - centres.Min(c => c.X) > centres.Max(c => c.Y) - centres.Min(c => c.Y);

            //Value labels go from the first to the last value at the ends of the plot area, category labels sit in the middle of their slots.
            //Horizontal axes run left to right along the bottom of the plot area, vertical axes bottom to top along its left side.
            var isValueAxis = labels.All(l => double.TryParse(l.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out _));
            double start = horizontal ? plot.Left : plot.Bottom, end = horizontal ? plot.Right : plot.Top;
            var n = labels.Count;
            for (int i = 0; i < n; i++)
            {
                var slot = isValueAxis ? start + (end - start) * i / (n - 1) : start + (end - start) * (i + 0.5) / n;
                var b = labels[i].Bounds;
                double from = horizontal ? b.Left : b.Top, to = horizontal ? b.Right : b.Bottom;
                var reach = labels[i].FontSize / 2;
                Assert.IsTrue(slot >= from - reach && slot <= to + reach, $"Label {labels[i]} does not span its position {slot:0.##}");
                if (horizontal && Math.Abs(labels[i].Angle) < 0.01)
                {
                    Assert.AreEqual(slot, b.Center.X, AlignTolerance, $"Label {labels[i]} is not centred on its position");
                }
            }

            //The labels line up on the side next to the axis, outside the plot area.
            if (horizontal)
            {
                AssertSame(labels.Select(l => l.Bounds.Top), AlignTolerance, "The tops of the labels");
                Assert.IsTrue(labels.All(l => l.Bounds.Top >= plot.Bottom - 1), "A label reaches into the plot area");
            }
            else
            {
                AssertSame(labels.Select(l => l.Bounds.Right), AlignTolerance, "The right ends of the labels");
                Assert.IsTrue(labels.All(l => l.Bounds.Right <= plot.Left + 1), "A label reaches into the plot area");
            }
            AssertNoOverlap(labels);
        }
        #endregion

        #region Titles
        [TestMethod]
        public void Titles_AreCentredOnTheChartAndPlotArea_OutsideTheAxisLabels()
        {
            var d = Draw("ColumnTitles");
            var chartArea = d.RectBox("ChartArea");
            var plot = d.RectBox("PlotArea_Rectangle");
            var blocks = d.TextBlocks();
            TextBlock Title(string text) => blocks.Single(b => b.Text == text);
            var categoryLabels = d.TextBlocksIn("Axis_0_Textboxes");
            var valueLabels = d.TextBlocksIn("Axis_1_Textboxes");

            var chartTitle = Title("Sales by region").Bounds;
            Assert.AreEqual(chartArea.Center.X, chartTitle.Center.X, AlignTolerance, "The chart title is not centred on the chart");
            Assert.IsTrue(chartTitle.Bottom <= plot.Top, "The chart title overlaps the plot area");

            var categoryTitle = Title("Category axis").Bounds;
            Assert.AreEqual(plot.Center.X, categoryTitle.Center.X, AlignTolerance, "The category axis title is not centred on the plot area");
            Assert.IsTrue(categoryTitle.Top >= categoryLabels.Max(l => l.Bounds.Bottom), "The category axis title overlaps the axis labels");

            var valueTitle = Title("Value axis");
            Assert.AreEqual(-90, valueTitle.Angle, 0.01);
            Assert.AreEqual(plot.Center.Y, valueTitle.Bounds.Center.Y, AlignTolerance, "The value axis title is not centred on the plot area");
            Assert.IsTrue(valueTitle.Bounds.Right <= valueLabels.Min(l => l.Bounds.Left), "The value axis title overlaps the axis labels");
        }

        [TestMethod]
        public void RotatedTitle_IsCentredOnTheChart_AndTurnedWithItsBackground()
        {
            var d = Draw("ColumnRotatedTitle");
            var chartArea = d.RectBox("ChartArea");
            var title = d.TextBlocks().Single(b => b.Text == "Rotated title");
            var background = d.Of(DrawnKind.Rect).Single(r => r.Label == "Textbox_BG");

            Assert.AreEqual(-30, title.Angle, 0.01);
            Assert.AreEqual(chartArea.Center.X, Pt.Average(background.Points).X, AlignTolerance, "The title is not centred on the chart");
            Assert.IsTrue(background.Bounds.Bottom <= d.RectBox("PlotArea_Rectangle").Top + 1, "The title overlaps the plot area");
        }
        #endregion

        #region Text boxes
        [TestMethod]
        [DataRow("ColumnRotatedTitle")]
        [DataRow("ColumnDataLabelsRotatedFilled")]
        public void TextBackgrounds_TurnWithTheirText_AndFitItEvenly(string scenario)
        {
            var d = Draw(scenario);
            var backgrounds = d.Of(DrawnKind.Rect).Where(r => r.Label == "Textbox_BG").ToList();
            var blocks = d.TextBlocks();
            Assert.IsTrue(backgrounds.Count > 0, "No text backgrounds were drawn");

            var leftMargins = new List<double>();
            foreach (var background in backgrounds)
            {
                var inside = blocks.Where(b => b.Runs.All(r => r.TextQuad().All(p => IsInside(p, background.Points)))).ToList();
                Assert.AreEqual(1, inside.Count, $"Expected the text of one label inside the background {background}");
                var block = inside[0];

                //The background is a rectangle turned by the text's angle.
                var edge = background.Points[1] - background.Points[0];
                Assert.AreEqual(0, Math.Abs(Math.Sin((edge.AngleDegrees - block.Angle) * Math.PI / 180d)), 0.001, $"The background {background} is not turned with its text");

                //As far from the text at both ends: the box is as wide as the text and the left and right margins, which are the same.
                var direction = block.Runs[0].Direction;
                var along = background.Points.Select(p => p.Dot(direction)).ToList();
                var left = block.Runs.Min(r => r.Start.Dot(direction)) - along.Min();
                var right = along.Max() - block.Runs.Max(r => r.End.Dot(direction));
                Assert.AreEqual(left, right, AlignTolerance, $"The text {block} is not centred in its background");
                Assert.IsTrue(left > 0, $"The text {block} reaches the edge of its background");
                leftMargins.Add(left);
            }
            AssertSame(leftMargins, AlignTolerance, "The margins of the text backgrounds");
        }
        #endregion

        #region Data labels
        /// <summary>
        /// The labels that are not axis labels. Only used for charts without titles or trendlines, so these are the data labels.
        /// </summary>
        static List<TextBlock> DataLabels(SvgDrawing d) => d.TextBlocks().Where(b => b.Runs[0].Names.Any(n => n.StartsWith("Axis_") && n.EndsWith("_Textboxes")) == false).ToList();

        static List<Box> Columns(SvgDrawing d) => d.Of(DrawnKind.Rect).Where(r => r.Label == "PlotArea_Series").Select(r => r.Bounds).ToList();

        [TestMethod]
        [DataRow("ColumnDataLabels")]
        [DataRow("ColumnDataLabelsRotatedFilled")]
        [DataRow("ColumnDataLabelsRotated90")]
        public void ColumnDataLabels_SitCentredAboveTheirColumns(string scenario)
        {
            var d = Draw(scenario);
            var columns = Columns(d);
            var labels = DataLabels(d);
            Assert.AreEqual(columns.Count, labels.Count, "One label per column");

            var chartTop = d.RectBox("ChartArea").Top;
            var offsets = new List<double>();
            var gaps = new List<double>();
            for (int i = 0; i < columns.Count; i++)
            {
                var b = labels[i].Bounds;
                offsets.Add(b.Center.X - columns[i].Center.X);
                gaps.Add(columns[i].Top - b.Bottom);
                Assert.IsTrue(Math.Abs(offsets[i]) < labels[i].FontSize, $"Label {labels[i]} is not over its column {columns[i]}");
            }

            //Every label is as far above its column, unless it would then reach above the chart: then it is moved down, into the column.
            var usualGap = gaps.Max();
            Assert.IsTrue(usualGap >= -AlignTolerance && usualGap < 2 * labels.Max(l => l.FontSize), $"The labels are not just above their columns: {usualGap:0.##}px");
            var fitsAbove = columns.Select((c, i) => c.Top - usualGap - labels[i].Bounds.Height >= chartTop).ToList();
            Assert.IsTrue(fitsAbove.Contains(true), "No label fits above its column");
            for (int i = 0; i < columns.Count; i++)
            {
                if (fitsAbove[i])
                {
                    Assert.AreEqual(usualGap, gaps[i], AlignTolerance, $"Label {labels[i]} is not as far above its column {columns[i]} as the others");
                }
                else
                {
                    Assert.IsTrue(gaps[i] < usualGap, $"Label {labels[i]} does not fit above its column {columns[i]} but was not moved down");
                }
            }

            //The labels that fit are placed alike across their columns. A label that is moved down is also moved a little to the left,
            //as Excel does (see SvgDataLabelPoint.AdjustPositionIfOutsideChartAndNotManualLayout).
            var usualOffset = offsets.Where((o, i) => fitsAbove[i]).ToList();
            AssertSame(usualOffset, AlignTolerance, "Where the labels are across their columns");
            for (int i = 0; i < columns.Count; i++)
            {
                if (fitsAbove[i] == false)
                {
                    Assert.IsTrue(offsets[i] < usualOffset[0] - AlignTolerance, $"Label {labels[i]} was moved down but not to the left, as Excel does");
                }
            }
        }

        [TestMethod]
        public void BarDataLabels_SitJustPastTheEndOfTheirBars()
        {
            var d = Draw("BarDataLabelsRotated");
            var bars = Columns(d);
            var labels = DataLabels(d);
            Assert.AreEqual(bars.Count, labels.Count, "One label per bar");

            var offsets = new List<double>();
            var gaps = new List<double>();
            for (int i = 0; i < bars.Count; i++)
            {
                var b = labels[i].Bounds;
                offsets.Add(b.Center.Y - bars[i].Center.Y);
                gaps.Add(b.Left - bars[i].Right);
                Assert.IsTrue(Math.Abs(offsets[i]) < labels[i].FontSize, $"Label {labels[i]} is not beside its bar {bars[i]}");
                Assert.IsTrue(gaps[i] >= -AlignTolerance && gaps[i] < 2 * labels[i].FontSize, $"Label {labels[i]} is not just past its bar {bars[i]}");
            }
            AssertSame(offsets, AlignTolerance, "Where the labels are across their bars");
            AssertSame(gaps, AlignTolerance, "How far the labels are past their bars");
        }
        #endregion

        #region Pies
        sealed class Slice
        {
            public Pt Apex, ArcStart, ArcEnd;
            public double Radius;
            public List<Pt> Points;

            public Pt Middle
            {
                get
                {
                    var a = ArcStart - Apex; var b = ArcEnd - Apex;
                    var m = a * (1 / a.Length) + b * (1 / b.Length);
                    return m * (1 / m.Length);
                }
            }
        }

        static List<Slice> Slices(SvgDrawing d) => d.Of(DrawnKind.Path).Where(p => p.ArcRadius > 0 && p.Points.Count >= 3)
            .Select(p => new Slice { Apex = p.Points[0], ArcStart = p.Points[1], ArcEnd = p.Points[2], Radius = p.ArcRadius, Points = p.Points }).ToList();

        static double Cross(Pt a, Pt b) => a.X * b.Y - a.Y * b.X;

        [TestMethod]
        [DataRow("PieLabels")]
        [DataRow("PieRotatedLabels")]
        [DataRow("PieRotatedLabelsRotatedText")]
        [DataRow("PieRotatedExploded")]
        public void PieLabels_SitInsideTheirSlices(string scenario)
        {
            var d = Draw(scenario);
            var slices = Slices(d);
            var labels = DataLabels(d);
            Assert.AreEqual(slices.Count, labels.Count, "One label per slice");
            for (int i = 0; i < slices.Count; i++)
            {
                var s = slices[i];
                var c = labels[i].Bounds.Center - s.Apex;
                Assert.IsTrue(Cross(s.ArcStart - s.Apex, c) >= 0 && Cross(c, s.ArcEnd - s.Apex) >= 0 && c.Length < s.Radius,
                    $"Label {labels[i]} is not inside slice {i + 1}");
            }
        }

        [TestMethod]
        [DataRow("PieLabels", 0d)]
        [DataRow("PieRotatedLabels", 0d)]
        [DataRow("PieRotatedExploded", 0d)]
        [DataRow("PieRotatedLabelsRotatedText", -30d)]
        public void PieLabels_KeepTheirOwnAngle_WhenThePieIsTurned(string scenario, double textAngle)
        {
            var labels = DataLabels(Draw(scenario));
            Assert.IsTrue(labels.Count > 0);
            foreach (var run in labels.SelectMany(l => l.Runs))
            {
                Assert.AreEqual(textAngle, run.Angle, 0.01, $"{run}");
            }
        }

        [TestMethod]
        public void TurnedPie_IsTheUnturnedPieTurnedAroundItsCentre()
        {
            var turned = Slices(Draw("PieRotatedLabels"));
            var unturned = Slices(Draw("PieRotatedLabels", drawing => ((ExcelPieChart)drawing).FirstSliceAngle = 0));
            Assert.AreEqual(unturned.Count, turned.Count);
            for (int i = 0; i < turned.Count; i++)
            {
                AssertSamePoints(unturned[i].Points.Select(p => p.RotateAround(unturned[i].Apex, 60)), turned[i].Points, $"Slice {i + 1}");
            }
        }

        [TestMethod]
        public void ExplodedSlices_MoveOutAlongTheirMiddles_AllAsFar()
        {
            var exploded = Slices(Draw("PieRotatedExploded"));
            var centre = Slices(Draw("PieRotatedExploded", drawing => ((ExcelPieChart)drawing).Series[0].Explosion = 0))[0].Apex;

            var distances = new List<double>();
            foreach (var s in exploded)
            {
                var offset = s.Apex - centre;
                Assert.IsTrue(offset.Length > 1, "The slice is not moved out");
                Assert.AreEqual(0, Cross(offset * (1 / offset.Length), s.Middle), 0.01, "The slice is not moved along its middle");
                Assert.IsTrue(offset.Dot(s.Middle) > 0, "The slice is moved inwards");
                distances.Add(offset.Length);
            }
            AssertSame(distances, PointTolerance, "How far the slices are moved out");
        }

        [TestMethod]
        [DataRow("PieLeaderLines", 0d)]
        [DataRow("PieRotatedLeaderLines", 60d)]
        public void PieLeaderLines_EndAtTheOuterEdgeOfTheirSlices(string scenario, double firstSliceAngle)
        {
            //Each leader line must end at the middle of its slice's arc, and labels 1 and 2 belong to slices 1 and 2.
            var d = Draw(scenario);
            var slices = Slices(d);
            var lines = d.Of(DrawnKind.Line).Where(l => l.Stroke == "gray").ToList();

            //Two lines per moved label: a short one out of the label's side and the leader line to the slice.
            Assert.AreEqual(4, lines.Count, string.Join(Environment.NewLine, lines));
            for (int i = 0; i < 2; i++)
            {
                var s = slices[i];
                var expected = s.Apex + s.Middle * s.Radius;
                var leaderLine = lines[i * 2 + 1];
                Assert.AreEqual(expected.X, leaderLine.Points[1].X, 0.1, $"Leader line {i + 1} x");
                Assert.AreEqual(expected.Y, leaderLine.Points[1].Y, 0.1, $"Leader line {i + 1} y");
                //The two lines meet.
                AssertSamePoints(new[] { lines[i * 2].Points[1] }, new[] { leaderLine.Points[0] }, $"The lines of label {i + 1}");
            }
            //The first slice starts at the top, turned by the first slice angle.
            var startAngle = Math.Atan2(slices[0].ArcStart.X - slices[0].Apex.X, slices[0].Apex.Y - slices[0].ArcStart.Y) * 180 / Math.PI;
            Assert.AreEqual(firstSliceAngle, startAngle, 0.1);
        }
        #endregion

        #region Shapes
        [TestMethod]
        [DataRow("ShapeRotatedText", 30d)]
        [DataRow("ShapeRotatedArrowText", -65d)]
        public void RotatedShape_IsTheUnrotatedShapeTurnedAroundItsCentre_TextIncluded(string scenario, double rotation)
        {
            var turned = Draw(scenario);
            var unturned = Draw(scenario, drawing => ((ExcelShape)drawing).Rotation = 0);

            var unturnedPaths = unturned.Of(DrawnKind.Path).ToList();
            var turnedPaths = turned.Of(DrawnKind.Path).ToList();
            Assert.IsTrue(unturnedPaths.Count > 0);
            Assert.AreEqual(unturnedPaths.Count, turnedPaths.Count);
            var centre = Box.Of(unturnedPaths.SelectMany(p => p.Points)).Center;
            for (int i = 0; i < turnedPaths.Count; i++)
            {
                AssertSamePoints(unturnedPaths[i].Points.Select(p => p.RotateAround(centre, rotation)), turnedPaths[i].Points, $"Path {i + 1}");
            }

            //The licence notice is placed on the canvas, not in the shape.
            var unturnedText = unturned.Of(DrawnKind.Text).Where(t => t.Text.Contains("Created with EPPlus") == false).ToList();
            var turnedText = turned.Of(DrawnKind.Text).Where(t => t.Text.Contains("Created with EPPlus") == false).ToList();
            Assert.IsTrue(unturnedText.Count > 0);
            Assert.AreEqual(unturnedText.Count, turnedText.Count);
            for (int i = 0; i < turnedText.Count; i++)
            {
                Assert.AreEqual(unturnedText[i].Text, turnedText[i].Text);
                AssertSamePoints(new[] { unturnedText[i].Start.RotateAround(centre, rotation) }, new[] { turnedText[i].Start }, $"The start of \"{turnedText[i].Text}\"");
                Assert.AreEqual(unturnedText[i].Angle + rotation, turnedText[i].Angle, 0.01, $"The angle of \"{turnedText[i].Text}\"");
                Assert.AreEqual(unturnedText[i].TextLength, turnedText[i].TextLength, PointTolerance, $"The length of \"{turnedText[i].Text}\"");
            }
        }
        #endregion

        #region Tests of SvgDrawing
        const string Head = "<svg width=\"100\" height=\"50\" viewBox=\"0 0 100 50\" xmlns=\"http://www.w3.org/2000/svg\" xmlns:xlink=\"http://www.w3.org/1999/xlink\">";
        const string Tail = "</svg>";

        static List<Pt> PointsOf(string body) => new SvgDrawing(Head + body + Tail).Items.SelectMany(i => i.Points).ToList();

        [TestMethod]
        public void SvgDrawing_AppliesNestedGroups()
        {
            var flat = "<g transform=\"translate(10,20)\"><rect x=\"0\" y=\"0\" width=\"5\" height=\"5\" fill=\"red\"/></g>";
            var nested = "<g data-name=\"Outer\" transform=\"translate(5,5)\"><g data-name=\"Inner\" transform=\"translate(5,15)\">" +
                         "<rect x=\"0\" y=\"0\" width=\"5\" height=\"5\" fill=\"red\"/></g></g>";
            AssertSamePoints(PointsOf(flat), PointsOf(nested), "rect");
        }

        [TestMethod]
        public void SvgDrawing_RotationAroundAPivot_EqualsParentPivotGroups()
        {
            var pivot = "<g transform=\"rotate(-45, 20, 10)\"><rect x=\"10\" y=\"5\" width=\"20\" height=\"10\" fill=\"blue\"/></g>";
            var parentPivot = "<g transform=\"translate(20, 10) rotate(-45)\"><g transform=\"translate(-20, -10)\">" +
                              "<rect x=\"10\" y=\"5\" width=\"20\" height=\"10\" fill=\"blue\"/></g></g>";
            var origin = "<g transform=\"rotate(-45)\" transform-origin=\"20 10\"><rect x=\"10\" y=\"5\" width=\"20\" height=\"10\" fill=\"blue\"/></g>";
            AssertSamePoints(PointsOf(pivot), PointsOf(parentPivot), "parent pivot");
            AssertSamePoints(PointsOf(pivot), PointsOf(origin), "transform-origin");
        }

        [TestMethod]
        public void SvgDrawing_ResolvesUseElements_AndSkipsWhatIsNotDrawn()
        {
            var direct = "<line x1=\"0\" y1=\"10\" x2=\"50\" y2=\"10\" stroke=\"#d9d9d9\"/>";
            var viaUse = "<defs><line id=\"grid\" x1=\"0\" y1=\"0\" x2=\"50\" y2=\"0\" stroke=\"#d9d9d9\"/></defs>" +
                         "<rect x=\"0\" y=\"0\" width=\"80\" height=\"40\" fill=\"none\"/><use x=\"0\" y=\"10\" href=\"#grid\"/>";
            AssertSamePoints(PointsOf(direct), PointsOf(viaUse), "line");
        }

        [TestMethod]
        public void SvgDrawing_ReadsPathsAsABrowserDoes()
        {
            AssertSamePoints(PointsOf("<path d=\"M0 0L10 0L10 10Z\" fill=\"red\"/>"), PointsOf("<path d=\"M0 0L10 0L10 10Z10 10\" fill=\"red\"/>"), "numbers after Z");
            AssertSamePoints(PointsOf("<path d=\"M5 5 L15 5 L20 5 L20 15 A5 5 0 0 1 15 20 Z\" fill=\"red\"/>"),
                             PointsOf("<path d=\"m5 5 l10 0 h5 v10 a5 5 0 0 1 -5 5 z\" fill=\"red\"/>"), "relative path");
        }

        [TestMethod]
        public void SvgDrawing_GroupsTextRunsPerTextBody()
        {
            var svg = Head +
                "<g data-name=\"Textbody\"><text font-size=\"10\"><tspan x=\"0\" y=\"10\" textLength=\"20\">North</tspan><tspan x=\"0\" y=\"22\" textLength=\"5\">3</tspan></text></g>" +
                "<g data-name=\"Textbody\" transform=\"rotate(90, 50, 25)\"><text font-size=\"10\"><tspan x=\"50\" y=\"25\" textLength=\"20\">South</tspan></text></g>" +
                Tail;
            var blocks = new SvgDrawing(svg).TextBlocks();
            Assert.AreEqual(2, blocks.Count);
            Assert.AreEqual("North 3", blocks[0].Text);
            Assert.AreEqual(90, blocks[1].Angle, 0.001);
            AssertSamePoints(new[] { new Pt(50, 45) }, new[] { blocks[1].Runs[0].End }, "the end of the turned run");
        }
        #endregion

        #region Assertions
        static void AssertSame(IEnumerable<double> values, double tolerance, string what)
        {
            var list = values.ToList();
            Assert.IsTrue(list.Max() - list.Min() <= tolerance,
                $"{what} differ by {list.Max() - list.Min():0.###}px: {string.Join(", ", list.Select(v => v.ToString("0.##", CultureInfo.InvariantCulture)))}");
        }

        static void AssertSamePoints(IEnumerable<Pt> expected, IEnumerable<Pt> actual, string what)
        {
            var e = expected.ToList();
            var a = actual.ToList();
            Assert.AreEqual(e.Count, a.Count, $"{what}: the number of points");
            for (int i = 0; i < e.Count; i++)
            {
                Assert.IsTrue((e[i] - a[i]).Length <= PointTolerance, $"{what}: point {i + 1} is {a[i]}, expected {e[i]}");
            }
        }

        static void AssertNoOverlap(List<TextBlock> labels)
        {
            for (int i = 0; i < labels.Count; i++)
            {
                for (int j = i + 1; j < labels.Count; j++)
                {
                    foreach (var a in labels[i].Runs)
                    {
                        foreach (var b in labels[j].Runs)
                        {
                            Assert.IsFalse(Overlap(a.TextQuad(), b.TextQuad()), $"Labels {labels[i]} and {labels[j]} overlap");
                        }
                    }
                }
            }
        }

        /// <summary>
        /// Whether two convex polygons overlap (separating axis test). Touching is not overlapping.
        /// </summary>
        static bool Overlap(List<Pt> a, List<Pt> b)
        {
            foreach (var polygon in new[] { a, b })
            {
                for (int i = 0; i < polygon.Count; i++)
                {
                    var edge = polygon[(i + 1) % polygon.Count] - polygon[i];
                    var normal = new Pt(-edge.Y, edge.X);
                    var pa = a.Select(p => p.Dot(normal)).ToList();
                    var pb = b.Select(p => p.Dot(normal)).ToList();
                    if (pa.Max() <= pb.Min() + 0.01 || pb.Max() <= pa.Min() + 0.01)
                    {
                        return false;
                    }
                }
            }
            return true;
        }

        /// <summary>
        /// Whether a point is inside a convex polygon, or on its edge.
        /// </summary>
        static bool IsInside(Pt p, List<Pt> polygon)
        {
            int sign = 0;
            for (int i = 0; i < polygon.Count; i++)
            {
                var edge = polygon[(i + 1) % polygon.Count] - polygon[i];
                var c = Cross(edge, p - polygon[i]);
                if (Math.Abs(c) < 0.01 * edge.Length)
                {
                    continue;
                }
                var s = Math.Sign(c);
                if (sign != 0 && s != sign)
                {
                    return false;
                }
                sign = s;
            }
            return true;
        }
        #endregion
    }
}
