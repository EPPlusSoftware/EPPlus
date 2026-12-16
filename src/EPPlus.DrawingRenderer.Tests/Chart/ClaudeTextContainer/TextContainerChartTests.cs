using EPPlus.DrawingRenderer.Svg;
using EPPlusImageRenderer;
using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Drawing.Chart;
using System.Drawing;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTextContainer
{
    /// <summary>
    /// Chart-level tests for the places that used DrawingTextBox and now use DrawingTextContainer:
    /// chart title, axis titles, data labels and trendline labels.
    /// Axis value labels also use DrawingTextContainer but must not get a background rectangle.
    /// The charts use the default chart font, so exact sizes are not asserted, only relations
    /// that must hold whatever font is used.
    /// </summary>
    [TestClass]
    public class TextContainerChartTests : TestBase
    {
        const double Delta = 0.0001;
        const string ChartName = "Chart1";

        #region Helpers
        private static ExcelPackage CreatePackage(out ExcelBarChart chart)
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            var package = new ExcelPackage();
            var ws = package.Workbook.Worksheets.Add("Sheet1");
            ws.Cells["A1"].Value = "Category";
            ws.Cells["B1"].Value = "Value";
            var categories = new[] { "North", "South", "East", "West" };
            for (int i = 0; i < categories.Length; i++)
            {
                ws.Cells[i + 2, 1].Value = categories[i];
                ws.Cells[i + 2, 2].Value = (i + 1) * 2 + 1; //3, 5, 7, 9 -> trendline y = 2x + 1
            }
            chart = ws.Drawings.AddBarChart(ChartName, eBarChartType.ColumnClustered);
            chart.SetPosition(1, 0, 4, 0);
            chart.SetSize(600, 400);
            chart.Series.Add("Sheet1!B2:B5", "Sheet1!A2:A5");
            chart.Legend.Remove();
            return package;
        }

        private static ChartRenderer CreateRenderer(ExcelChart chart)
        {
            return new ChartRenderer(chart, new SvgRenderOptions());
        }

        private static int CountOf(string s, string value)
        {
            int count = 0, ix = 0;
            while ((ix = s.IndexOf(value, ix, StringComparison.Ordinal)) >= 0)
            {
                count++;
                ix += value.Length;
            }
            return count;
        }

        const string BackgroundRectName = "data-name=\"Textbox_BG\"";
        const string TextBoxGroupName = "data-name=\"Textbox_Group\"";
        #endregion

        #region Axis labels must not change
        [TestMethod]
        public void AxisLabels_DoNotGetBackgroundRectangle()
        {
            using (var p = CreatePackage(out var chart))
            {
                //No title, axis titles, data labels or trendlines: the only text containers are axis labels.
                var svg = chart.ToSvg();

                Assert.AreEqual(0, CountOf(svg, BackgroundRectName),
                    "Axis value labels use DrawingTextContainer but must not get a text box background rectangle.");
                StringAssert.Contains(svg, "North", "The axis labels were not rendered.");
            }
        }

        [TestMethod]
        public void AxisLabels_HaveNoTextBodyOffset()
        {
            //The margin fill is now sized by BoxWidth/BoxHeight, which include TextBody.Left/Top.
            //Axis label layout reads the fill through Width/Height, so it only stays the same while the offset is 0.
            using (var p = CreatePackage(out var chart))
            {
                var renderer = CreateRenderer(chart);
                var textBoxes = renderer.HorizontalAxis?.Textboxes?.TextBoxes;
                Assert.IsNotNull(textBoxes, "The horizontal axis labels were not created.");
                Assert.IsTrue(textBoxes.Count > 0, "The horizontal axis has no labels.");

                foreach (var tb in textBoxes)
                {
                    Assert.AreEqual(0d, tb.TextBody.Left, Delta, "An axis label text body has a left offset.");
                    Assert.AreEqual(0d, tb.TextBody.Top, Delta, "An axis label text body has a top offset.");
                    Assert.AreEqual(tb.LeftMargin + tb.TextBody.Width + tb.RightMargin, tb.BoxWidth, Delta);
                    Assert.AreEqual(tb.TopMargin + tb.TextBody.Height + tb.BottomMargin, tb.BoxHeight, Delta);
                }
            }
        }
        #endregion

        #region Chart title
        [TestMethod]
        public void ChartTitle_IsTextContainerWithStyledBackground()
        {
            using (var p = CreatePackage(out var chart))
            {
                chart.Title.Text = "Sales by region";
                chart.Title.Fill.Style = eFillStyle.SolidFill;
                chart.Title.Fill.Color = Color.FromArgb(255, 255, 0);

                var renderer = CreateRenderer(chart);
                var textBox = renderer.Title.TextBox;

                Assert.IsNotNull(textBox);
                var boxGroup = textBox.TextBody.Parent.Parent;
                Assert.AreSame(textBox.Rectangle, boxGroup.ChildObjects[0], "The title background must be drawn below the text.");
                StringAssert.Contains(textBox.Rectangle.Style.FillColor.ToLowerInvariant(), "ffff00");
                Assert.AreEqual(textBox.BoxWidth, textBox.Rectangle.Width, Delta);
                Assert.AreEqual(textBox.BoxHeight, textBox.Rectangle.Height, Delta);
                Assert.AreSame(textBox.Rectangle, renderer.Title.Rectangle, "The title renderer's Rectangle must be the text box background.");
            }
        }

        [TestMethod]
        public void ChartTitle_Svg_HasOneBackgroundBeforeTitleText()
        {
            using (var p = CreatePackage(out var chart))
            {
                chart.Title.Text = "UniqueTitleText";
                chart.Title.Fill.Style = eFillStyle.SolidFill;
                chart.Title.Fill.Color = Color.FromArgb(255, 255, 0);

                var svg = chart.ToSvg();

                var groupIx = svg.IndexOf($"data-name=\"{ChartName}_Title_Rect\"", StringComparison.Ordinal);
                Assert.IsTrue(groupIx >= 0, "The title group should keep its name. SVG: " + svg);
                var rectIx = svg.IndexOf(BackgroundRectName, groupIx, StringComparison.Ordinal);
                var textIx = svg.IndexOf("UniqueTitleText", groupIx, StringComparison.Ordinal);
                Assert.IsTrue(rectIx > groupIx && textIx > rectIx, "The title background must be inside the title group and before the text.");
                Assert.AreEqual(1, CountOf(svg, BackgroundRectName), "Only the chart title should have a background rectangle.");
                Assert.AreEqual(1, CountOf(svg, "UniqueTitleText"), "The title text should be rendered once.");
            }
        }

        [TestMethod]
        public void ChartTitle_RectangleLocalBottomAndRight_AreBoxSize()
        {
            //ChartRenderer/DrawingChart place the plot area at Title.Rectangle.Bottom + margin, and the
            //horizontal axis title code reads Rectangle.Right. Both are local values and must not include the margins.
            using (var p = CreatePackage(out var chart))
            {
                chart.Title.Text = "Sales by region";
                chart.XAxis.Title.Text = "Category axis";

                var renderer = CreateRenderer(chart);
                var title = renderer.Title;
                var axisTitle = renderer.HorizontalAxis.Title;

                Assert.IsTrue(title.TextBox.TopMargin > 0, "Precondition: the title has a top margin.");
                Assert.AreEqual(title.TextBox.BoxHeight, title.Rectangle.Bottom, Delta);
                Assert.AreEqual(title.TextBox.BoxWidth, title.Rectangle.Right, Delta);
                Assert.AreEqual(axisTitle.TextBox.BoxWidth, axisTitle.Rectangle.Right, Delta);
                Assert.AreEqual(axisTitle.TextBox.BoxHeight, axisTitle.Rectangle.Bottom, Delta);
            }
        }

        [TestMethod]
        public void ChartTitle_IsCentredOnUnrotatedWidth()
        {
            using (var p = CreatePackage(out var chart))
            {
                chart.Title.Text = "Sales by region";

                var renderer = CreateRenderer(chart);
                var textBox = renderer.Title.TextBox;

                Assert.AreEqual(0d, textBox.Rotation, Delta);
                Assert.AreEqual((renderer.Bounds.Width - textBox.BoxWidth) / 2, textBox.Left, 0.5,
                    "The title should be centred using the unrotated box width.");
                Assert.AreEqual(textBox.BoxWidth, textBox.GetRotatedBoxWidth(), Delta);
                Assert.AreEqual(textBox.BoxHeight, textBox.GetRotatedBoxHeight(), Delta);
                Assert.AreEqual(textBox.BoxHeight, renderer.Title.GetHeightOverlay(), Delta);
            }
        }
        #endregion

        #region Axis titles
        [TestMethod]
        public void VerticalAxisTitle_IsNotRotated_ByDefault()
        {
            //EPPlus creates axis titles unrotated, unlike Excel, which rotates a vertical axis title by default.
            using (var p = CreatePackage(out var chart))
            {
                chart.YAxis.Title.Text = "Value axis";

                var renderer = CreateRenderer(chart);
                Assert.IsNotNull(renderer.VerticalAxis?.Title, "The vertical axis title was not created.");
                var textBox = renderer.VerticalAxis.Title.TextBox;

                Assert.AreEqual(0d, textBox.Rotation, Delta);
                Assert.AreEqual(textBox.BoxWidth, textBox.GetRotatedBoxWidth(), Delta);
                Assert.AreEqual(textBox.BoxHeight, textBox.GetRotatedBoxHeight(), Delta);
                Assert.AreEqual(textBox.BoxWidth, textBox.Rectangle.Width, Delta);
                Assert.AreEqual(textBox.BoxHeight, textBox.Rectangle.Height, Delta);
            }
        }

        [TestMethod]
        public void VerticalAxisTitle_IsRotatedQuarterTurn_AndSwapsRotatedSize()
        {
            using (var p = CreatePackage(out var chart))
            {
                chart.YAxis.Title.Text = "Value axis";
                chart.YAxis.Title.TextBody.Rotation = -90;

                var outputFile = GetOutputFile("", "VerticalAxisTitleIsRotated.xlsx");
                p.SaveAs(outputFile);

                var renderer = CreateRenderer(chart);
                Assert.IsNotNull(renderer.VerticalAxis?.Title, "The vertical axis title was not created.");
                var textBox = renderer.VerticalAxis.Title.TextBox;

                Assert.AreEqual(-90d, textBox.Rotation, Delta, "The text body rotation should be applied to the text box.");
                Assert.IsTrue(textBox.BoxWidth > textBox.BoxHeight, "Precondition: the unrotated title is wider than high.");
                Assert.AreEqual(textBox.BoxHeight, textBox.GetRotatedBoxWidth(), 0.001);
                Assert.AreEqual(textBox.BoxWidth, textBox.GetRotatedBoxHeight(), 0.001);

                //The background is sized unrotated and rotates with the container.
                Assert.AreEqual(textBox.BoxWidth, textBox.Rectangle.Width, Delta);
                Assert.AreEqual(textBox.BoxHeight, textBox.Rectangle.Height, Delta);
                var bounds = textBox.Rectangle.GetGlobalBoundingbox();
                Assert.AreEqual(textBox.GetRotatedBoxWidth(), bounds.Width, 0.001);
                Assert.AreEqual(textBox.GetRotatedBoxHeight(), bounds.Height, 0.001);
            }
        }

        [TestMethod]
        public void VerticalAxisTitle_IsLeftOfPlotArea()
        {
            using (var p = CreatePackage(out var chart))
            {
                chart.YAxis.Title.Text = "Value axis";

                var renderer = CreateRenderer(chart);
                var bounds = renderer.VerticalAxis.Title.TextBox.Rectangle.GetGlobalBoundingbox();
                var plotLeft = renderer.Plotarea.Rectangle.GlobalLeft;

                Assert.IsTrue(bounds.Right <= plotLeft + 0.5,
                    $"The rotated vertical axis title (right edge {bounds.Right}) should not overlap the plot area (left {plotLeft}).");
                Assert.IsTrue(bounds.Left >= -0.5, $"The vertical axis title starts outside the chart ({bounds.Left}).");
            }
        }

        [TestMethod]
        public void HorizontalAxisTitle_IsNotRotated_AndCentredUnderPlotArea()
        {
            using (var p = CreatePackage(out var chart))
            {
                chart.XAxis.Title.Text = "Category axis";

                var renderer = CreateRenderer(chart);
                Assert.IsNotNull(renderer.HorizontalAxis?.Title, "The horizontal axis title was not created.");
                var textBox = renderer.HorizontalAxis.Title.TextBox;

                Assert.AreEqual(0d, textBox.Rotation, Delta);
                Assert.AreEqual(textBox.BoxWidth, textBox.GetRotatedBoxWidth(), Delta);

                var titleCentre = textBox.Rectangle.GlobalLeft + textBox.BoxWidth / 2;
                var plotCentre = renderer.Plotarea.Rectangle.GlobalLeft + renderer.Plotarea.Rectangle.Width / 2;
                Assert.AreEqual(plotCentre, titleCentre, 1d, "The horizontal axis title should be centred under the plot area.");
            }
        }

        [TestMethod]
        public void TitleAndAxisTitles_EachHaveOneBackground()
        {
            using (var p = CreatePackage(out var chart))
            {
                chart.Title.Text = "Main";
                chart.XAxis.Title.Text = "Category axis";
                chart.YAxis.Title.Text = "Value axis";

                var svg = chart.ToSvg();

                Assert.AreEqual(3, CountOf(svg, BackgroundRectName),
                    "Expected exactly one background for the chart title and each axis title, and none for axis labels.");
            }
        }
        #endregion

        #region Data labels
        [TestMethod]
        public void DataLabels_EachLabelHasOneBackground()
        {
            using (var p = CreatePackage(out var chart))
            {
                chart.Series[0].DataLabel.ShowValue = true;

                var svg = chart.ToSvg();

                var boxes = CountOf(svg, TextBoxGroupName);
                Assert.IsTrue(boxes >= 4, $"Expected at least one text box per data point, found {boxes}.");
                Assert.AreEqual(boxes, CountOf(svg, BackgroundRectName), "Every data label text box should have exactly one background rectangle.");
                foreach (var value in new[] { ">3<", ">5<", ">7<", ">9<" })
                {
                    StringAssert.Contains(svg, value, "A data label value is missing.");
                }
            }
        }

        [TestMethod]
        public void RotatedDataLabels_RotateAroundTheirCentre()
        {
            using (var p = CreatePackage(out var chart))
            {
                chart.Series[0].DataLabel.ShowValue = true;
                chart.Series[0].DataLabel.TextBody.Rotation = -45;

                var svg = chart.ToSvg();

                //The data label text box is rotated with InnerRotation around the box centre (SetRotationAnchorInner(Middle)):
                //the rotation group sits on the centre and the box is moved back from it.
                var rotations = TextContainerSvgRotation.GetAll(svg).Where(r => r.Angle != 0).ToList();
                Assert.IsTrue(rotations.Count >= 4, "Expected a rotated text box per data label. SVG: " + svg);
                foreach (var rotation in rotations)
                {
                    Assert.AreEqual(45d, System.Math.Abs(rotation.Angle), 0.0001);
                    Assert.AreEqual(-rotation.PivotX, rotation.OffsetX, 0.01, "The box must be moved back from its rotation point. SVG: " + svg);
                    Assert.AreEqual(-rotation.PivotY, rotation.OffsetY, 0.01, "The box must be moved back from its rotation point. SVG: " + svg);
                }
            }
        }

        [TestMethod]
        public void RotatedDataLabels_BackgroundTurnsWithText()
        {
            //The background is in the rotation group with the text, so in every label the order must be:
            //the label group, the rotation, the background, the text.
            using (var p = CreatePackage(out var chart))
            {
                chart.Series[0].DataLabel.ShowValue = true;
                chart.Series[0].DataLabel.TextBody.Rotation = -45;
                chart.Series[0].DataLabel.Fill.Style = eFillStyle.SolidFill;
                chart.Series[0].DataLabel.Fill.Color = Color.FromArgb(255, 255, 0);

                var svg = chart.ToSvg();

                var labels = 0;
                var ix = svg.IndexOf(TextBoxGroupName, StringComparison.Ordinal);
                while (ix >= 0)
                {
                    labels++;
                    var next = svg.IndexOf(TextBoxGroupName, ix + 1, StringComparison.Ordinal);
                    var end = next < 0 ? svg.Length : next;
                    var label = svg.Substring(ix, end - ix);

                    var rotIx = label.IndexOf("rotate(", StringComparison.Ordinal);
                    var bgIx = label.IndexOf(BackgroundRectName, StringComparison.Ordinal);
                    var textIx = label.IndexOf("<text", StringComparison.Ordinal);
                    Assert.IsTrue(rotIx >= 0, $"Label {labels} is not rotated. SVG: {label}");
                    Assert.IsTrue(bgIx > rotIx, $"The background of label {labels} is not inside the rotated group. SVG: {label}");
                    Assert.IsTrue(textIx > bgIx, $"The background of label {labels} must come before its text. SVG: {label}");

                    ix = next;
                }
                Assert.IsTrue(labels >= 4, $"Expected at least one rotated label per data point, found {labels}.");
            }
        }

        [TestMethod]
        public void RotatedDataLabels_StayCentredOnTheirUnrotatedPosition()
        {
            //The label is placed by its rotated bounding box and must turn around the centre of its box,
            //so the rotation point written to the SVG must be the box centre.
            using (var p = CreatePackage(out var chart))
            {
                chart.Series[0].DataLabel.ShowValue = true;
                chart.Series[0].DataLabel.TextBody.Rotation = -45;

                var svg = chart.ToSvg();

                var rotations = TextContainerSvgRotation.GetAll(svg).Where(r => r.Angle != 0).ToList();
                Assert.IsTrue(rotations.Count >= 4, "Expected a rotated text box per data label. SVG: " + svg);
                foreach (var rotation in rotations)
                {
                    Assert.IsTrue(rotation.PivotX > 1 && rotation.PivotY > 1,
                        "A data label is rotated around its top-left corner instead of its centre. SVG: " + svg);
                }
            }
        }
        #endregion

        #region Trendline label
        [TestMethod]
        public void TrendlineLabel_HasOneBackground_AndTextOnce()
        {
            using (var p = CreatePackage(out var chart))
            {
                var trendline = chart.Series[0].TrendLines.Add(eTrendLine.Linear);
                trendline.DisplayEquation = true;

                var svg = chart.ToSvg();

                Assert.AreEqual(1, CountOf(svg, TextBoxGroupName), "Expected one text box for the trendline label.");
                Assert.AreEqual(1, CountOf(svg, BackgroundRectName), "The trendline label should have one background rectangle.");
                Assert.AreEqual(1, CountOf(svg, "y = "), "The equation should be rendered exactly once. SVG: " + svg);
            }
        }

        [TestMethod]
        public void TrendlineLabel_EquationAndRSquared_AreSeparateParagraphs()
        {
            using (var p = CreatePackage(out var chart))
            {
                var trendline = chart.Series[0].TrendLines.Add(eTrendLine.Linear);
                trendline.DisplayEquation = true;
                trendline.DisplayRSquaredValue = true;

                var svg = chart.ToSvg();

                Assert.AreEqual(1, CountOf(svg, "y = "), "The equation should be rendered exactly once.");
                Assert.AreEqual(1, CountOf(svg, "R² = ") + CountOf(svg, "R&#178; = "), "The R squared value should be rendered exactly once.");
            }
        }
        #endregion
    }
}
