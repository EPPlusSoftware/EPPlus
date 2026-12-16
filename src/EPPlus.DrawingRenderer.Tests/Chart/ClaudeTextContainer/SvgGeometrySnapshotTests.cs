using OfficeOpenXml;
using System.Runtime.CompilerServices;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTextContainer
{
    /// <summary>
    /// Compares what the SVG of a set of charts draws with snapshot files (see <see cref="SvgGeometrySnapshot"/>).
    /// Only where things are drawn and how they look is compared, so a change in how the SVG is structured
    /// (groups added, split or renamed, titles, ids) does not fail the test, but moving, resizing, rotating
    /// or restyling anything that is drawn does.
    ///
    /// To accept a new output on purpose, run the tests with the environment variable EPPLUS_UPDATE_SNAPSHOTS=1:
    /// every snapshot that differs is rewritten and its test is reported as inconclusive. Review the change in the diff.
    /// A missing snapshot is written from the current output in the same way.
    /// The charts use the default chart fonts of this machine, so the snapshots are only valid on a machine
    /// with the same fonts installed.
    /// </summary>
    [TestClass]
    public class SvgGeometrySnapshotTests : TestBase
    {
        internal const string UpdateVariable = "EPPLUS_UPDATE_SNAPSHOTS";
        const string SnapshotFolderName = "SvgSnapshots";

        #region Scenarios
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
        [DataRow("LineTrendline")]
        [DataRow("PieLabels")]
        [DataRow("PieRotatedLabels")]
        [DataRow("PieRotatedLabelsRotatedText")]
        [DataRow("PieRotatedExploded")]
        [DataRow("ShapeRotatedText")]
        [DataRow("ShapeRotatedArrowText")]
        [DataRow("BarCategoryLabelsMinus45")]
        [DataRow("ColumnValueLabels30")]
        public void Svg_MatchesSnapshot(string scenario)
        {
            var svg = RenderSvg(scenario);
            CompareWithSnapshot(scenario, svg);
        }

        [TestMethod]
        [DataRow("PieLabels")]
        [DataRow("PieRotatedLabels")]
        [DataRow("PieRotatedLabelsRotatedText")]
        [DataRow("PieRotatedExploded")]
        public void PiePaths_HaveNoNumbersAfterClose(string scenario)
        {
            //A close command (Z) takes no coordinates. Browsers stop reading a path at the first error, and so does
            //the snapshot, so numbers after Z draw nothing and would not show up in a snapshot.
            var svg = RenderSvg(scenario);
            var paths = System.Text.RegularExpressions.Regex.Matches(svg, "<path\\b[^>]*?\\sd=\"([^\"]*)\"");
            Assert.IsTrue(paths.Count > 0, "The chart has no paths");
            foreach (System.Text.RegularExpressions.Match path in paths)
            {
                var d = path.Groups[1].Value;
                Assert.IsFalse(System.Text.RegularExpressions.Regex.IsMatch(d, "[Zz]\\s*[-+.\\d]"), "Numbers after a close command in d=\"" + d + "\"");
            }
        }

        internal static string RenderSvg(string scenario)
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ChartScenarios.FillData(ws);
                var drawing = ChartScenarios.CreateDrawing(ws, scenario);
                return drawing.ToSvg();
            }
        }
        #endregion

        #region Comparison
        internal static string GetSnapshotFolder([CallerFilePath] string sourceFile = "")
        {
            return Path.Combine(Path.GetDirectoryName(sourceFile), SnapshotFolderName);
        }

        private static void CompareWithSnapshot(string scenario, string svg)
        {
            var actual = SvgGeometrySnapshot.Create(svg, $"the chart scenario '{scenario}'");
            var folder = GetSnapshotFolder();
            var snapshotFile = Path.Combine(folder, scenario + ".txt");
            if (File.Exists(snapshotFile) == false)
            {
                Directory.CreateDirectory(folder);
                File.WriteAllText(snapshotFile, actual);
                Assert.Inconclusive($"No snapshot existed. It was written from the current output: {snapshotFile}");
            }

            var report = SvgGeometrySnapshot.Compare(File.ReadAllText(snapshotFile), actual);
            if (report == null)
            {
                return;
            }
            if (Environment.GetEnvironmentVariable(UpdateVariable) == "1")
            {
                File.WriteAllText(snapshotFile, actual);
                Assert.Inconclusive($"The snapshot was updated ({UpdateVariable}=1): {snapshotFile}{Environment.NewLine}{report}");
            }

            var actualFolder = Path.Combine(Path.GetTempPath(), "EPPlusSvgSnapshotActual");
            Directory.CreateDirectory(actualFolder);
            var actualSvg = Path.Combine(actualFolder, scenario + ".svg");
            var actualSnapshot = Path.Combine(actualFolder, scenario + ".txt");
            File.WriteAllText(actualSvg, svg);
            File.WriteAllText(actualSnapshot, actual);
            Assert.Fail($"What '{scenario}' draws differs from the snapshot. {report}{Environment.NewLine}" +
                        $"Snapshot: {snapshotFile}{Environment.NewLine}Actual: {actualSnapshot}{Environment.NewLine}SVG: {actualSvg}{Environment.NewLine}" +
                        $"To accept the new output, run the tests with {UpdateVariable}=1.");
        }
        #endregion

        #region Tests of the snapshot and the comparison
        const string Head = "<svg width=\"100\" height=\"50\" viewBox=\"0 0 100 50\" xmlns=\"http://www.w3.org/2000/svg\" xmlns:xlink=\"http://www.w3.org/1999/xlink\">";
        const string Tail = "</svg>";

        private static string Snap(string body) => SvgGeometrySnapshot.Create(Head + body + Tail);

        private static string Diff(string expectedBody, string actualBody) => SvgGeometrySnapshot.Compare(Snap(expectedBody), Snap(actualBody));

        [TestMethod]
        public void Snapshot_IgnoresHowGroupsAreSplitAndNamed()
        {
            var flat = "<g transform=\"translate(10,20)\"><rect x=\"0\" y=\"0\" width=\"5\" height=\"5\" fill=\"#ff0000\"/></g>";
            var nested = "<g data-name=\"Outer\" transform=\"translate(5,5)\"><g data-name=\"Inner\" transform=\"translate(5,15)\">" +
                         "<title>a title</title><rect x=\"0\" y=\"0\" width=\"5\" height=\"5\" data-name=\"Box\" fill=\"#FF0000\"/></g></g>";

            Assert.IsNull(Diff(flat, nested));
        }

        [TestMethod]
        public void Snapshot_RotationAroundAPivot_EqualsParentPivotGroups()
        {
            //rotate(a, cx, cy) on one group draws the same as a group at the pivot holding the rotation and a child moved back.
            var pivot = "<g transform=\"rotate(-45, 20, 10)\"><rect x=\"10\" y=\"5\" width=\"20\" height=\"10\" fill=\"blue\"/></g>";
            var parentPivot = "<g data-name=\"Rotation\" transform=\"translate(20, 10) rotate(-45)\"><g data-name=\"RotationOffset\" transform=\"translate(-20, -10)\">" +
                              "<rect x=\"10\" y=\"5\" width=\"20\" height=\"10\" fill=\"blue\"/></g></g>";

            Assert.IsNull(Diff(pivot, parentPivot));
        }

        [TestMethod]
        public void Snapshot_IgnoresInvisibleElements_IdsAndFontSubsetNames()
        {
            var a = "<defs><clipPath id=\"e12345678_clip\"><rect x=\"0\" y=\"0\" width=\"50\" height=\"50\"/></clipPath></defs>" +
                    "<g clip-path=\"url(#e12345678_clip)\"><text x=\"1\" y=\"10\" font-family=\"'ABCDEF+Carlito', Arial\" fill=\"#000\">Hi</text></g>";
            var b = "<defs><clipPath id=\"e9abcdef0_clip\"><rect x=\"0\" y=\"0\" width=\"50\" height=\"50\"/></clipPath></defs>" +
                    "<rect x=\"0\" y=\"0\" width=\"80\" height=\"40\" fill=\"none\"/><rect x=\"0\" y=\"0\" width=\"80\" height=\"40\" fill=\"blue\" fill-opacity=\"0\"/>" +
                    "<g clip-path=\"url(#e9abcdef0_clip)\"><text x=\"1\" y=\"10\" font-family=\"'QWERTY+Carlito', Arial\" fill=\"#000\">Hi</text></g>";

            Assert.IsNull(Diff(a, b));
        }

        [TestMethod]
        public void Snapshot_ResolvesUseElements()
        {
            var direct = "<line x1=\"0\" y1=\"10\" x2=\"50\" y2=\"10\" stroke=\"#d9d9d9\" stroke-width=\"1\"/>";
            var viaUse = "<defs><line id=\"e12345678_grid\" x1=\"0\" y1=\"0\" x2=\"50\" y2=\"0\" stroke=\"#d9d9d9\" stroke-width=\"1\"/></defs>" +
                         "<use x=\"0\" y=\"10\" href=\"#e12345678_grid\"/>";

            Assert.IsNull(Diff(direct, viaUse));
        }

        [TestMethod]
        public void Snapshot_AppliesTransformOrigin()
        {
            var origin = "<g transform=\"rotate(90)\" transform-origin=\"10 10\"><rect x=\"10\" y=\"10\" width=\"4\" height=\"2\" fill=\"red\"/></g>";
            var pivot = "<g transform=\"rotate(90, 10, 10)\"><rect x=\"10\" y=\"10\" width=\"4\" height=\"2\" fill=\"red\"/></g>";

            Assert.IsNull(Diff(origin, pivot));
        }

        [TestMethod]
        public void Snapshot_PathStopsAtNumbersAfterZ_AsABrowserDoes()
        {
            //The pie slices are written with the end point repeated after Z. A browser draws the path up to that error.
            Assert.IsNull(Diff("<path d=\"M0 0L10 0L10 10Z10 10\" fill=\"red\"/>", "<path d=\"M0 0L10 0L10 10Z\" fill=\"red\"/>"));
        }

        [TestMethod]
        public void Snapshot_RelativePath_EqualsAbsolutePath()
        {
            Assert.IsNull(Diff("<path d=\"m5 5 l10 0 h5 v10 a5 5 0 0 1 -5 5 z\" fill=\"red\"/>",
                               "<path d=\"M5 5 L15 5 L20 5 L20 15 A5 5 0 0 1 15 20 Z\" fill=\"red\"/>"));
        }

        [TestMethod]
        public void Compare_ReportsAMovedElement_WithHowFarItMoved()
        {
            var report = Diff("<rect x=\"10\" y=\"10\" width=\"5\" height=\"5\" fill=\"red\" data-name=\"Box\"/>",
                              "<rect x=\"12.5\" y=\"10\" width=\"5\" height=\"5\" fill=\"red\" data-name=\"Box\"/>");

            Assert.IsNotNull(report);
            StringAssert.Contains(report, "changed  rect 'Box'");
            StringAssert.Contains(report, "moved by (2.5, 0)px");
        }

        [TestMethod]
        public void Compare_AllowsRoundingNoise()
        {
            Assert.IsNull(Diff("<rect x=\"10\" y=\"10\" width=\"5\" height=\"5\" fill=\"red\"/>",
                               "<rect x=\"10.004\" y=\"9.998\" width=\"5\" height=\"5\" fill=\"red\"/>"));
        }

        [TestMethod]
        public void Compare_ReportsAChangedRotation()
        {
            Assert.IsNotNull(Diff("<g transform=\"rotate(-45, 20, 10)\"><rect x=\"10\" y=\"5\" width=\"20\" height=\"10\" fill=\"blue\"/></g>",
                                  "<g transform=\"rotate(-44, 20, 10)\"><rect x=\"10\" y=\"5\" width=\"20\" height=\"10\" fill=\"blue\"/></g>"));
        }

        [TestMethod]
        public void Compare_ReportsAChangedFill()
        {
            var report = Diff("<rect x=\"10\" y=\"10\" width=\"5\" height=\"5\" fill=\"#ff0000\"/>",
                              "<rect x=\"10\" y=\"10\" width=\"5\" height=\"5\" fill=\"#00ff00\"/>");

            Assert.IsNotNull(report);
            StringAssert.Contains(report, "fill=#ff0000 -> #00ff00");
        }

        [TestMethod]
        public void Compare_ReportsChangedText_EvenWhenItIsANumber()
        {
            //Text is compared exactly: a number in the text must not get the number tolerance.
            Assert.IsNotNull(Diff("<text x=\"1\" y=\"10\" fill=\"#000\">0.15</text>",
                                  "<text x=\"1\" y=\"10\" fill=\"#000\">0.16</text>"));
        }

        [TestMethod]
        public void Compare_ReportsAnInsertedElementOnce()
        {
            var rects = "<rect x=\"0\" y=\"0\" width=\"5\" height=\"5\" fill=\"red\"/><rect x=\"20\" y=\"0\" width=\"5\" height=\"5\" fill=\"red\"/>";
            var withLine = "<rect x=\"0\" y=\"0\" width=\"5\" height=\"5\" fill=\"red\"/><line x1=\"0\" y1=\"0\" x2=\"5\" y2=\"5\" stroke=\"black\"/>" +
                           "<rect x=\"20\" y=\"0\" width=\"5\" height=\"5\" fill=\"red\"/>";

            var report = Diff(rects, withLine);

            Assert.IsNotNull(report);
            StringAssert.Contains(report, "1 difference(s)");
            StringAssert.Contains(report, "inserted line");
        }

        [TestMethod]
        public void Compare_ReportsAChangedCanvas()
        {
            var a = SvgGeometrySnapshot.Create(Head + Tail);
            var b = SvgGeometrySnapshot.Create(Head.Replace("width=\"100\"", "width=\"102\"") + Tail);

            Assert.IsNotNull(SvgGeometrySnapshot.Compare(a, b));
        }

        [TestMethod]
        public void Compare_IgnoresTheLabels()
        {
            Assert.IsNull(Diff("<g data-name=\"A\"><rect x=\"0\" y=\"0\" width=\"5\" height=\"5\" fill=\"red\"/></g>",
                               "<g data-name=\"B\"><rect x=\"0\" y=\"0\" width=\"5\" height=\"5\" fill=\"red\"/></g>"));
        }
        #endregion
    }
}
