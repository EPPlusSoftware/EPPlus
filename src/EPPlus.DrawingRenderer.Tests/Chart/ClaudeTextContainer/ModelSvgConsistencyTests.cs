using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.DrawingRenderer.Svg;
using EPPlus.Export.ImageRenderer.RenderItems.Shared;
using EPPlus.Export.Utils;
using EPPlus.Graphics;
using EPPlus.Graphics.Geometry;
using EPPlusImageRenderer;
using OfficeOpenXml;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTextContainer
{
    /// <summary>
    /// Checks that the SVG puts every element where the model says it is.
    /// The model's position of an item is <see cref="Transform.GetWorldMatrix"/> (the local matrices of the item and its parents)
    /// together with the item's own position and size. Anything the SVG writer adds that is not in those
    /// (RotationPoint, TransformOrigin, GroupRotation, GroupScale, geometry stored outside the Transform, parents the writer
    /// does not visit) makes the model and the output disagree, and the code that reads positions from the model goes wrong.
    ///
    /// Each chart is rendered once. The model tree is walked the way the SVG writer walks it, and every item is paired
    /// with the element it wrote. Every transform in the SVG is applied to get where the element ends up, and that is compared with the model.
    /// - Groups and paragraphs: paired with the &lt;g data-name&gt; elements in document order. Their matrices must be equal.
    /// - Rectangles, lines, ellipses and paths: paired with the elements of the same kind directly in their group. Their bounds must be equal.
    /// - Text runs: paired with the &lt;tspan&gt; elements of their paragraph. The SVG x must be the run's left edge and the
    ///   baseline (SVG y) must lie inside the run's box.
    /// The leaf and text run checks place the SVG geometry with the model's matrix of the group it is written in, not the SVG's,
    /// so a group that is already wrong (reported by the group check) does not make every leaf in it fail as well:
    /// they only report where a leaf disagrees with the group it is written in.
    /// Groups without a name write no data-name, so the leaves directly in them are not checked; their transforms are still applied.
    /// The model is in points and the SVG in pixels (96 per inch).
    /// </summary>
    [TestClass]
    public class ModelSvgConsistencyTests : TestBase
    {
        internal const double MatrixTolerance = 0.001;
        internal const double PointTolerance = 0.02;
        internal const double PixelsToPoints = 72d / 96d;
        const int MaxListedMismatches = 25;

        #region Tests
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
        public void Groups_SvgTransformMatchesModel(string scenario)
        {
            var render = Render(scenario);
            var mismatches = new List<string>();

            foreach (var pair in render.Pairs)
            {
                var model = FromModel(pair.Item.GetWorldMatrix());
                var difference = model.Difference(pair.SvgWorld);
                if (difference != null)
                {
                    mismatches.Add($"{Describe(pair)}: {difference}");
                }
            }

            AssertNoMismatches(scenario, "group transforms", mismatches, render);
        }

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
        public void Leaves_SvgBoundsMatchModel(string scenario)
        {
            var render = Render(scenario);
            var mismatches = new List<string>();

            foreach (var pair in render.Pairs.Where(p => p.Item is GroupRenderItem))
            {
                var children = pair.Item.ChildObjects.OfType<RenderItem>().ToList();
                CompareLeaves(pair, children.OfType<RectRenderItem>().ToList(), "rect", RectBounds, mismatches);
                CompareLeaves(pair, children.OfType<LineRenderItem>().ToList(), "line", LineBounds, mismatches);
                CompareLeaves(pair, children.OfType<EllipseRenderItem>().ToList(), "ellipse", EllipseBounds, mismatches);
                CompareLeaves(pair, children.OfType<PathRenderItem>().ToList(), "path", PathBounds, mismatches);
            }

            AssertNoMismatches(scenario, "leaf bounds", mismatches, render);
        }

        [TestMethod]
        [DataRow("ColumnTitles")]
        [DataRow("ColumnRotatedTitle")]
        [DataRow("ColumnAxisLabelsMinus45")]
        [DataRow("ColumnDataLabelsRotated90")]
        [DataRow("LineTrendline")]
        [DataRow("PieRotatedLabelsRotatedText")]
        public void TextRuns_SvgPositionMatchesModel(string scenario)
        {
            var render = Render(scenario);
            var mismatches = new List<string>();

            foreach (var pair in render.Pairs.Where(p => p.Item is ParagraphRenderItem))
            {
                var paragraph = (ParagraphRenderItem)pair.Item;
                var runs = paragraph.Runs ?? new List<TextRunRenderItem>();
                var text = pair.Element.Elements().FirstOrDefault(e => e.Name.LocalName == "text");
                var spans = text == null ? new List<XElement>() : text.Elements().Where(e => e.Name.LocalName == "tspan").ToList();
                if (spans.Count != runs.Count)
                {
                    mismatches.Add($"{Describe(pair)}: {runs.Count} runs in the model, {spans.Count} tspans in the SVG");
                    continue;
                }
                for (int i = 0; i < runs.Count; i++)
                {
                    var run = runs[i];
                    var x = SvgGeometry.Number(spans[i].Attribute("x")?.Value);
                    var y = SvgGeometry.Number(spans[i].Attribute("y")?.Value);
                    //Where the SVG puts the start of the baseline, in the run's own coordinates.
                    var world = FromModel(paragraph.GetWorldMatrix()).Apply(x, y).ToPoints();
                    var local = run.TransformPointToLocal(new Vector2(world.X, world.Y));
                    if (Math.Abs(local.X) > PointTolerance)
                    {
                        mismatches.Add($"{Describe(pair)} run {i} '{run.CurrentText}': the SVG x is {local.X:0.###}pt from the run's left edge");
                    }
                    if (local.Y < -PointTolerance || local.Y > run.Height + PointTolerance)
                    {
                        mismatches.Add($"{Describe(pair)} run {i} '{run.CurrentText}': the SVG baseline is at {local.Y:0.###}pt in the run, " +
                                       $"outside its box (height {run.Height:0.###}pt)");
                    }
                }
            }

            AssertNoMismatches(scenario, "text runs", mismatches, render);
        }
        #endregion

        #region Rendering and pairing
        sealed class RenderResult
        {
            public string Svg;
            public List<Pair> Pairs = new List<Pair>();
            public string PairingProblem;
        }

        sealed class Pair
        {
            public RenderItem Item;
            public XElement Element;
            public SvgAffine SvgWorld;
        }

        sealed class SvgGroup
        {
            public string Name;
            public XElement Element;
            public SvgAffine World;
        }

        private static RenderResult Render(string scenario)
        {
            ExcelPackage.License.SetNonCommercialOrganization("EPPlus Project");
            using (var p = new ExcelPackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                ChartScenarios.FillData(ws);
                var chart = ChartScenarios.CreateChart(ws, scenario);

                //As ExcelDrawing.ToSvg does, but the model is kept.
                var options = new SvgRenderOptions();
                var renderer = new ChartRenderer(chart, options);
                var sb = new StringBuilder();
                var shapeRenderer = new SvgShapeRenderer(chart.GetBoundingBox(), sb, options, renderer.RenderContext);
                shapeRenderer.Render(renderer.RenderItems);

                var result = new RenderResult { Svg = sb.ToString() };

                var modelGroups = new List<RenderItem>();
                foreach (var item in renderer.RenderItems)
                {
                    CollectModelGroups(item, modelGroups);
                }

                var svgGroups = new List<SvgGroup>();
                var root = XDocument.Parse(result.Svg).Root;
                CollectSvgGroups(root, SvgAffine.Identity, svgGroups);

                //Pair in document order. A name that differs means the writer skipped or added something.
                var count = Math.Min(modelGroups.Count, svgGroups.Count);
                for (int i = 0; i < count; i++)
                {
                    if (modelGroups[i].Name != svgGroups[i].Name)
                    {
                        result.PairingProblem = $"Group {i}: the model has '{modelGroups[i].Name}', the SVG has '{svgGroups[i].Name}'. Only the first {i} groups were compared.";
                        return result;
                    }
                    result.Pairs.Add(new Pair { Item = modelGroups[i], Element = svgGroups[i].Element, SvgWorld = svgGroups[i].World });
                }
                if (modelGroups.Count != svgGroups.Count)
                {
                    result.PairingProblem = $"The model has {modelGroups.Count} named groups and paragraphs, the SVG {svgGroups.Count}.";
                }
                return result;
            }
        }

        /// <summary>
        /// The named items that write a &lt;g data-name&gt;, in the order the SVG writer visits them:
        /// groups (and their render item children) and paragraphs (whose runs are written inside them).
        /// </summary>
        private static void CollectModelGroups(Transform item, List<RenderItem> result)
        {
            if (item is RenderItem renderItem == false)
            {
                return;
            }
            if (renderItem.Type == RenderItemType.Group)
            {
                if (string.IsNullOrEmpty(renderItem.Name) == false)
                {
                    result.Add(renderItem);
                }
                foreach (var child in renderItem.ChildObjects)
                {
                    CollectModelGroups(child, result);
                }
            }
            else if (renderItem.Type == RenderItemType.Paragraph && string.IsNullOrEmpty(renderItem.Name) == false)
            {
                result.Add(renderItem);
            }
        }

        private static void CollectSvgGroups(XElement element, SvgAffine parentWorld, List<SvgGroup> result)
        {
            foreach (var child in element.Elements())
            {
                var name = child.Name.LocalName;
                if (name == "defs" || name == "clipPath" || name == "mask" || name == "filter")
                {
                    continue;
                }
                if (name != "g")
                {
                    continue;
                }
                var world = parentWorld.Then(SvgGeometry.LocalTransform(child));
                var dataName = child.Attribute("data-name")?.Value;
                if (dataName != null)
                {
                    result.Add(new SvgGroup { Name = dataName, Element = child, World = world });
                }
                CollectSvgGroups(child, world, result);
            }
        }
        #endregion

        #region Leaves
        delegate Rect? SvgBounds(XElement element, SvgAffine world);

        private static void CompareLeaves<T>(Pair pair, List<T> items, string elementName, SvgBounds svgBounds, List<string> mismatches) where T : RenderItem
        {
            var elements = pair.Element.Elements().Where(e => e.Name.LocalName == elementName).ToList();
            if (items.Count == 0 && elements.Count == 0)
            {
                return;
            }
            if (items.Count != elements.Count)
            {
                mismatches.Add($"{Describe(pair)}: {items.Count} {typeof(T).Name} in the model, {elements.Count} <{elementName}> in the SVG");
                return;
            }
            for (int i = 0; i < items.Count; i++)
            {
                var svg = svgBounds(elements[i], FromModel(pair.Item.GetWorldMatrix()));
                if (svg == null)
                {
                    continue;
                }
                var model = items[i].GetGlobalBoundingbox();
                if (Close(model.Left, svg.Left) == false || Close(model.Top, svg.Top) == false ||
                    Close(model.Right, svg.Right) == false || Close(model.Bottom, svg.Bottom) == false)
                {
                    mismatches.Add($"{Describe(pair)} {typeof(T).Name} {i}{NameOf(items[i])}: model bounds {Format(model)}, SVG bounds {Format(svg)}");
                }
            }
        }

        private static Rect? RectBounds(XElement e, SvgAffine world)
        {
            var x = SvgGeometry.Number(e.Attribute("x")?.Value);
            var y = SvgGeometry.Number(e.Attribute("y")?.Value);
            var w = SvgGeometry.Number(e.Attribute("width")?.Value);
            var h = SvgGeometry.Number(e.Attribute("height")?.Value);
            return world.Then(SvgGeometry.LocalTransform(e)).BoundsOf(new[] { (x, y), (x + w, y), (x, y + h), (x + w, y + h) });
        }

        private static Rect? LineBounds(XElement e, SvgAffine world)
        {
            var x1 = SvgGeometry.Number(e.Attribute("x1")?.Value);
            var y1 = SvgGeometry.Number(e.Attribute("y1")?.Value);
            var x2 = SvgGeometry.Number(e.Attribute("x2")?.Value);
            var y2 = SvgGeometry.Number(e.Attribute("y2")?.Value);
            return world.Then(SvgGeometry.LocalTransform(e)).BoundsOf(new[] { (x1, y1), (x2, y2) });
        }

        private static Rect? EllipseBounds(XElement e, SvgAffine world)
        {
            var cx = SvgGeometry.Number(e.Attribute("cx")?.Value);
            var cy = SvgGeometry.Number(e.Attribute("cy")?.Value);
            var rx = SvgGeometry.Number(e.Attribute("rx")?.Value);
            var ry = SvgGeometry.Number(e.Attribute("ry")?.Value);
            return world.Then(SvgGeometry.LocalTransform(e)).BoundsOf(new[] { (cx - rx, cy - ry), (cx + rx, cy - ry), (cx - rx, cy + ry), (cx + rx, cy + ry) });
        }

        static readonly Regex PathCommand = new Regex(@"([MmLlHhVvCcSsQqTtAaZz])([^MmLlHhVvCcSsQqTtAaZz]*)", RegexOptions.Compiled);

        /// <summary>
        /// The bounds of the points a path goes through (end points and control points; arcs only by their end points).
        /// Only absolute commands are supported, as the writer uses; a path with relative commands is skipped.
        /// </summary>
        private static Rect? PathBounds(XElement e, SvgAffine world)
        {
            var d = e.Attribute("d")?.Value;
            if (string.IsNullOrEmpty(d))
            {
                return null;
            }
            var points = new List<(double, double)>();
            double cx = 0, cy = 0;
            foreach (Match m in PathCommand.Matches(d))
            {
                var command = m.Groups[1].Value[0];
                var n = SvgGeometry.NumberPattern.Matches(m.Groups[2].Value).Cast<Match>().Select(x => SvgGeometry.Number(x.Value)).ToList();
                if (char.IsLower(command) && command != 'z')
                {
                    return null;
                }
                switch (command)
                {
                    case 'M':
                    case 'L':
                    case 'C':
                    case 'S':
                    case 'Q':
                    case 'T':
                        for (int i = 0; i + 1 < n.Count; i += 2)
                        {
                            cx = n[i]; cy = n[i + 1];
                            points.Add((cx, cy));
                        }
                        break;
                    case 'H':
                        foreach (var v in n) { cx = v; points.Add((cx, cy)); }
                        break;
                    case 'V':
                        foreach (var v in n) { cy = v; points.Add((cx, cy)); }
                        break;
                    case 'A':
                        for (int i = 0; i + 6 < n.Count; i += 7)
                        {
                            cx = n[i + 5]; cy = n[i + 6];
                            points.Add((cx, cy));
                        }
                        break;
                }
            }
            if (points.Count == 0)
            {
                return null;
            }
            return world.Then(SvgGeometry.LocalTransform(e)).BoundsOf(points);
        }
        #endregion

        #region Helpers

        /// <summary>
        /// The model's matrix, with the translation converted from points to pixels so it can be compared with the SVG.
        /// The model applies a point as p * M, which gives the same x' and y' as the SVG formula with these values.
        /// </summary>
        private static SvgAffine FromModel(Matrix3x3 m)
        {
            return new SvgAffine { A = m.A, B = m.B, C = m.C, D = m.D, E = m.E / PixelsToPoints, F = m.F / PixelsToPoints };
        }
        private static bool Close(double a, double b)
        {
            return Math.Abs(a - b) <= PointTolerance;
        }

        private static string Format(Rect r)
        {
            return $"({r.Left:0.###}, {r.Top:0.###})-({r.Right:0.###}, {r.Bottom:0.###})";
        }

        private static string NameOf(RenderItem item)
        {
            return string.IsNullOrEmpty(item.Name) ? "" : $" '{item.Name}'";
        }

        private static string Describe(Pair pair)
        {
            return $"{pair.Item.GetType().Name} '{pair.Item.Name}'";
        }

        private static void AssertNoMismatches(string scenario, string what, List<string> mismatches, RenderResult render)
        {
            var problems = new List<string>();
            if (render.PairingProblem != null)
            {
                problems.Add("Pairing: " + render.PairingProblem);
            }
            problems.AddRange(mismatches);
            if (problems.Count == 0)
            {
                return;
            }
            var listed = problems.Take(MaxListedMismatches).ToList();
            var more = problems.Count > listed.Count ? $"{Environment.NewLine}... and {problems.Count - listed.Count} more." : "";
            Assert.Fail($"'{scenario}': {problems.Count} {what} where the SVG and the model disagree " +
                        $"({render.Pairs.Count} groups paired):{Environment.NewLine}{string.Join(Environment.NewLine, listed)}{more}");
        }
        #endregion
    }

    /// <summary>
    /// What the model and SVG comparison needs on top of <see cref="SvgAffine"/>.
    /// </summary>
    internal static class ModelSvgAffineExtensions
    {
        /// <summary>
        /// Converts an SVG pixel coordinate to points.
        /// </summary>
        public static (double X, double Y) ToPoints(this (double X, double Y) pixels)
        {
            return (pixels.X * ModelSvgConsistencyTests.PixelsToPoints, pixels.Y * ModelSvgConsistencyTests.PixelsToPoints);
        }

        /// <summary>
        /// The axis-aligned bounds, in points, of pixel coordinates after this transform.
        /// </summary>
        public static Rect BoundsOf(this SvgAffine affine, IEnumerable<(double X, double Y)> points)
        {
            var p = points.Select(q => affine.Apply(q.X, q.Y).ToPoints()).ToList();
            return new Rect(p.Min(q => q.X), p.Min(q => q.Y), p.Max(q => q.X), p.Max(q => q.Y));
        }

        /// <summary>
        /// A description of how <paramref name="model"/> differs from <paramref name="svg"/>, or null if they are equal.
        /// </summary>
        public static string Difference(this SvgAffine model, SvgAffine svg)
        {
            var linear = Math.Max(Math.Max(Math.Abs(model.A - svg.A), Math.Abs(model.B - svg.B)), Math.Max(Math.Abs(model.C - svg.C), Math.Abs(model.D - svg.D)));
            var dx = (model.E - svg.E) * ModelSvgConsistencyTests.PixelsToPoints;
            var dy = (model.F - svg.F) * ModelSvgConsistencyTests.PixelsToPoints;
            if (linear <= ModelSvgConsistencyTests.MatrixTolerance && Math.Abs(dx) <= ModelSvgConsistencyTests.PointTolerance && Math.Abs(dy) <= ModelSvgConsistencyTests.PointTolerance)
            {
                return null;
            }
            return $"model {Describe(model)} vs SVG {Describe(svg)} (offset {dx:0.###}, {dy:0.###}pt)";
        }

        private static string Describe(SvgAffine a)
        {
            var sx = Math.Sqrt(a.A * a.A + a.B * a.B);
            var sy = Math.Sqrt(a.C * a.C + a.D * a.D);
            return $"[pos {a.E * ModelSvgConsistencyTests.PixelsToPoints:0.###}, {a.F * ModelSvgConsistencyTests.PixelsToPoints:0.###}pt, rot {a.AngleDegrees:0.##}, scale {sx:0.###}x{sy:0.###}]";
        }
    }
}
