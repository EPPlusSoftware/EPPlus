using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTextContainer
{
    /// <summary>
    /// A point or vector in canvas pixels.
    /// </summary>
    internal readonly struct Pt
    {
        public readonly double X, Y;

        public Pt(double x, double y) { X = x; Y = y; }

        public static Pt operator +(Pt a, Pt b) => new Pt(a.X + b.X, a.Y + b.Y);
        public static Pt operator -(Pt a, Pt b) => new Pt(a.X - b.X, a.Y - b.Y);
        public static Pt operator *(Pt a, double f) => new Pt(a.X * f, a.Y * f);

        public double Length => Math.Sqrt(X * X + Y * Y);
        public double Dot(Pt b) => X * b.X + Y * b.Y;

        /// <summary>
        /// The angle of the vector in degrees, as SVG measures it (clockwise, y down).
        /// </summary>
        public double AngleDegrees => Math.Atan2(Y, X) * 180d / Math.PI;

        /// <summary>
        /// The point turned around <paramref name="pivot"/>, in degrees, as SVG rotate(a, cx, cy) turns it.
        /// </summary>
        public Pt RotateAround(Pt pivot, double degrees)
        {
            var r = degrees * Math.PI / 180d;
            var d = this - pivot;
            return pivot + new Pt(d.X * Math.Cos(r) - d.Y * Math.Sin(r), d.X * Math.Sin(r) + d.Y * Math.Cos(r));
        }

        public static Pt Average(IEnumerable<Pt> points)
        {
            var list = points.ToList();
            return new Pt(list.Average(p => p.X), list.Average(p => p.Y));
        }

        public override string ToString() => "(" + X.ToString("0.##", CultureInfo.InvariantCulture) + "," + Y.ToString("0.##", CultureInfo.InvariantCulture) + ")";
    }

    /// <summary>
    /// An axis-aligned rectangle in canvas pixels.
    /// </summary>
    internal readonly struct Box
    {
        public readonly double Left, Top, Right, Bottom;

        public Box(double left, double top, double right, double bottom) { Left = left; Top = top; Right = right; Bottom = bottom; }

        public static Box Of(IEnumerable<Pt> points)
        {
            var list = points.ToList();
            return new Box(list.Min(p => p.X), list.Min(p => p.Y), list.Max(p => p.X), list.Max(p => p.Y));
        }

        public double Width => Right - Left;
        public double Height => Bottom - Top;
        public Pt Center => new Pt((Left + Right) / 2d, (Top + Bottom) / 2d);

        public bool Contains(Box other, double tolerance) =>
            other.Left >= Left - tolerance && other.Top >= Top - tolerance && other.Right <= Right + tolerance && other.Bottom <= Bottom + tolerance;

        public override string ToString() => $"[{new Pt(Left, Top)} - {new Pt(Right, Bottom)}]";
    }

    internal enum DrawnKind { Rect, Line, Ellipse, Path, Text }

    /// <summary>
    /// One drawn element (or text run) of an SVG, in canvas pixels after every transform.
    /// </summary>
    internal sealed class DrawnItem
    {
        public DrawnKind Kind;

        /// <summary>
        /// The data-name of the element or its nearest named group.
        /// </summary>
        public string Label;

        /// <summary>
        /// The data-names of the element and all its groups, nearest first.
        /// </summary>
        public List<string> Names = new List<string>();

        /// <summary>
        /// The group a text run belongs to (its text box), used to collect the runs of one label.
        /// </summary>
        internal XElement TextOwner;

        public string Fill;
        public string Stroke;

        /// <summary>
        /// Rect: its four corners in order. Line: its two end points. Path: the end point of every command, in order.
        /// Ellipse: the centre. Text: the four corners of <see cref="TextQuad"/>.
        /// </summary>
        public List<Pt> Points = new List<Pt>();

        /// <summary>
        /// Path: the radius of its first arc, 0 if it has none.
        /// </summary>
        public double ArcRadius;

        public string Text;
        public Pt Start;
        public double FontSize;
        public double TextLength;

        /// <summary>
        /// The angle the text runs at, in degrees (0 is left to right, positive turns clockwise).
        /// </summary>
        public double Angle;

        public bool HasName(string name) => Names.Contains(name);

        public Box Bounds => Box.Of(Points);

        public Pt Direction => new Pt(Math.Cos(Angle * Math.PI / 180d), Math.Sin(Angle * Math.PI / 180d));

        /// <summary>
        /// The direction from the baseline towards the top of the glyphs.
        /// </summary>
        public Pt Up => new Pt(Direction.Y, -Direction.X);

        public Pt End => Start + Direction * TextLength;

        /// <summary>
        /// The share of the font size the text quad reaches above and below the baseline. Kept below the real ascent and descent
        /// of any font, so a quad is always inside the glyphs' box: "inside" checks never fail because of the font.
        /// </summary>
        internal const double QuadAscent = 0.6, QuadDescent = 0.15;

        /// <summary>
        /// The text run as a turned rectangle: its length along the baseline, a little less than the font's height across it.
        /// </summary>
        public List<Pt> TextQuad()
        {
            var up = Up * (FontSize * QuadAscent);
            var down = Up * (-FontSize * QuadDescent);
            return new List<Pt> { Start + up, End + up, End + down, Start + down };
        }

        public override string ToString() => Kind == DrawnKind.Text
            ? $"text \"{Text}\" at {Start} angle {Angle:0.##} length {TextLength:0.##} ({Label})"
            : $"{Kind} {string.Join(" ", Points)} ({Label})";
    }

    /// <summary>
    /// A label made of the text runs of one text box, with its background rectangle if it has one.
    /// </summary>
    internal sealed class TextBlock
    {
        public List<DrawnItem> Runs = new List<DrawnItem>();

        public string Text => string.Join(" ", Runs.Select(r => r.Text));
        public double Angle => Runs[0].Angle;
        public double FontSize => Runs.Max(r => r.FontSize);
        public bool HasName(string name) => Runs[0].HasName(name);
        public Box Bounds => Box.Of(Runs.SelectMany(r => r.TextQuad()));

        public override string ToString() => $"\"{Text}\" {Bounds}";
    }

    /// <summary>
    /// Reads where an SVG draws things: every visible element and text run, in canvas pixels after all transforms
    /// (transform, transform-origin and use elements). Definitions, clip paths and elements that draw nothing are skipped.
    /// The tests check relations between the items (a label is centred on its column, a line ends on an arc) rather than
    /// stored numbers, so a change of font or of how the SVG is grouped does not break them.
    /// </summary>
    internal sealed class SvgDrawing
    {
        static readonly HashSet<string> NotDrawn = new HashSet<string>
        {
            "defs", "clipPath", "mask", "filter", "title", "desc", "metadata", "style", "script",
            "linearGradient", "radialGradient", "pattern", "marker", "symbol"
        };

        /// <summary>
        /// The groups that hold the text of one text box (the text body, or the margin group around it).
        /// </summary>
        static readonly HashSet<string> TextOwnerNames = new HashSet<string> { "Textbody", "MarginGroup" };

        readonly Dictionary<string, XElement> _byId = new Dictionary<string, XElement>();

        public readonly List<DrawnItem> Items = new List<DrawnItem>();
        public readonly string Svg;

        public SvgDrawing(string svg)
        {
            Svg = svg;
            var root = XDocument.Parse(svg, LoadOptions.PreserveWhitespace).Root;
            foreach (var e in root.DescendantsAndSelf())
            {
                var id = e.Attribute("id")?.Value;
                if (id != null && _byId.ContainsKey(id) == false)
                {
                    _byId.Add(id, e);
                }
            }
            var paint = new Paint().Inherit(root);
            foreach (var child in root.Elements())
            {
                Visit(child, SvgAffine.Identity, paint, new List<string>(), null, 0);
            }
        }

        #region Queries
        public IEnumerable<DrawnItem> Of(DrawnKind kind) => Items.Where(i => i.Kind == kind);

        public IEnumerable<DrawnItem> Labelled(string label) => Items.Where(i => i.Label == label);

        /// <summary>
        /// The one rectangle with this label.
        /// </summary>
        public Box RectBox(string label)
        {
            var rects = Of(DrawnKind.Rect).Where(r => r.Label == label).ToList();
            Assert.AreEqual(1, rects.Count, $"Expected one rect '{label}'");
            return rects[0].Bounds;
        }

        /// <summary>
        /// The text runs grouped per text box, in drawing order. The licence notice is left out.
        /// </summary>
        public List<TextBlock> TextBlocks()
        {
            var result = new List<TextBlock>();
            var byOwner = new Dictionary<XElement, TextBlock>();
            foreach (var run in Of(DrawnKind.Text).Where(t => t.Text.Contains("Created with EPPlus") == false))
            {
                if (byOwner.TryGetValue(run.TextOwner, out var block) == false)
                {
                    block = new TextBlock();
                    byOwner.Add(run.TextOwner, block);
                    result.Add(block);
                }
                block.Runs.Add(run);
            }
            return result;
        }

        public List<TextBlock> TextBlocksIn(string groupName) => TextBlocks().Where(b => b.HasName(groupName)).ToList();
        #endregion

        #region Reading the SVG
        sealed class Paint
        {
            public string Fill = "black";
            public double FillOpacity = 1;
            public string Stroke = "none";
            public double StrokeWidth = 1;
            public double StrokeOpacity = 1;
            public double Opacity = 1;
            public double FontSize = 16;

            public Paint Inherit(XElement element)
            {
                var style = ParseStyle(element.Attribute("style")?.Value);
                string Get(string name) => style.TryGetValue(name, out var v) ? v : element.Attribute(name)?.Value;
                var p = (Paint)MemberwiseClone();
                var value = Get("fill"); if (IsSet(value)) p.Fill = NormalizePaint(value);
                value = Get("fill-opacity"); if (IsSet(value)) p.FillOpacity = SvgGeometry.Number(value);
                value = Get("stroke"); if (IsSet(value)) p.Stroke = NormalizePaint(value);
                value = Get("stroke-width"); if (IsSet(value)) p.StrokeWidth = SvgGeometry.Number(value);
                value = Get("stroke-opacity"); if (IsSet(value)) p.StrokeOpacity = SvgGeometry.Number(value);
                value = Get("opacity"); if (IsSet(value)) p.Opacity *= SvgGeometry.Number(value);
                value = Get("font-size"); if (IsSet(value)) p.FontSize = SvgGeometry.Number(value);
                return p;
            }

            public bool HasVisibleFill => Fill != "none" && FillOpacity * Opacity > 0;
            public bool HasVisibleStroke => Stroke != "none" && StrokeWidth > 0 && StrokeOpacity * Opacity > 0;
        }

        void Visit(XElement element, SvgAffine parentWorld, Paint parentPaint, List<string> parentNames, XElement textOwner, int depth)
        {
            var name = element.Name.LocalName;
            if (NotDrawn.Contains(name) || depth > 64)
            {
                return;
            }
            var style = ParseStyle(element.Attribute("style")?.Value);
            var display = style.TryGetValue("display", out var d) ? d : element.Attribute("display")?.Value;
            var visibility = style.TryGetValue("visibility", out var v) ? v : element.Attribute("visibility")?.Value;
            if (display?.Trim() == "none" || visibility?.Trim() == "hidden")
            {
                return;
            }

            var world = parentWorld.Then(SvgGeometry.LocalTransform(element));
            var paint = parentPaint.Inherit(element);
            var names = parentNames;
            var dataName = element.Attribute("data-name")?.Value;
            if (string.IsNullOrEmpty(dataName) == false)
            {
                names = new List<string>(parentNames.Count + 1) { dataName };
                names.AddRange(parentNames);
                if (TextOwnerNames.Contains(dataName) && (textOwner == null || dataName == "Textbody"))
                {
                    textOwner = element;
                }
            }

            switch (name)
            {
                case "g":
                case "a":
                case "svg":
                case "switch":
                    foreach (var child in element.Elements())
                    {
                        Visit(child, world, paint, names, textOwner, depth + 1);
                    }
                    break;
                case "use":
                    var href = element.Attributes().FirstOrDefault(a => a.Name.LocalName == "href")?.Value;
                    if (href != null && href.StartsWith("#") && _byId.TryGetValue(href.Substring(1), out var target))
                    {
                        Visit(target, world.Then(SvgAffine.Translate(Num(element, "x"), Num(element, "y"))), paint, names, textOwner, depth + 1);
                    }
                    break;
                case "rect":
                    var x = Num(element, "x"); var y = Num(element, "y"); var w = Num(element, "width"); var h = Num(element, "height");
                    if (w > 0 && h > 0)
                    {
                        Add(DrawnKind.Rect, paint, true, names, Map(world, (x, y), (x + w, y), (x + w, y + h), (x, y + h)));
                    }
                    break;
                case "line":
                    Add(DrawnKind.Line, paint, false, names, Map(world, (Num(element, "x1"), Num(element, "y1")), (Num(element, "x2"), Num(element, "y2"))));
                    break;
                case "circle":
                case "ellipse":
                    Add(DrawnKind.Ellipse, paint, true, names, Map(world, (Num(element, "cx"), Num(element, "cy"))));
                    break;
                case "path":
                    var path = ReadPath(element.Attribute("d")?.Value, world, out var radius);
                    if (path.Count > 0)
                    {
                        var item = Add(DrawnKind.Path, paint, true, names, path);
                        if (item != null) item.ArcRadius = radius;
                    }
                    break;
                case "polyline":
                case "polygon":
                    var n = SvgGeometry.Numbers(element.Attribute("points")?.Value);
                    var pts = new List<(double, double)>();
                    for (int i = 0; i + 1 < n.Count; i += 2) pts.Add((n[i], n[i + 1]));
                    if (pts.Count > 0) Add(DrawnKind.Path, paint, true, names, Map(world, pts.ToArray()));
                    break;
                case "text":
                    AddText(element, world, paint, names, textOwner ?? element, depth);
                    break;
            }
        }

        DrawnItem Add(DrawnKind kind, Paint paint, bool hasArea, List<string> names, List<Pt> points)
        {
            var fill = hasArea && paint.HasVisibleFill ? paint.Fill : null;
            var stroke = paint.HasVisibleStroke ? paint.Stroke : null;
            if (fill == null && stroke == null)
            {
                return null;
            }
            var item = new DrawnItem { Kind = kind, Fill = fill, Stroke = stroke, Names = names, Label = names.FirstOrDefault() ?? "", Points = points };
            Items.Add(item);
            return item;
        }

        void AddText(XElement text, SvgAffine world, Paint paint, List<string> names, XElement owner, int depth)
        {
            var direct = string.Concat(text.Nodes().OfType<XText>().Select(t => t.Value));
            if (string.IsNullOrWhiteSpace(direct) == false)
            {
                AddRun(direct, text, world, paint, names, owner);
            }
            foreach (var span in text.Elements().Where(s => s.Name.LocalName == "tspan"))
            {
                AddSpan(span, world, paint, names, owner, depth + 1);
            }
        }

        void AddSpan(XElement span, SvgAffine world, Paint parentPaint, List<string> names, XElement owner, int depth)
        {
            if (depth > 64) return;
            var paint = parentPaint.Inherit(span);
            var children = span.Elements().Where(s => s.Name.LocalName == "tspan").ToList();
            if (children.Count == 0)
            {
                AddRun(span.Value, span, world, paint, names, owner);
                return;
            }
            var direct = string.Concat(span.Nodes().OfType<XText>().Select(t => t.Value));
            if (string.IsNullOrWhiteSpace(direct) == false)
            {
                AddRun(direct, span, world, paint, names, owner);
            }
            foreach (var child in children)
            {
                AddSpan(child, world, paint, names, owner, depth + 1);
            }
        }

        void AddRun(string content, XElement element, SvgAffine world, Paint paint, List<string> names, XElement owner)
        {
            if (paint.HasVisibleFill == false && paint.HasVisibleStroke == false || string.IsNullOrWhiteSpace(content))
            {
                return;
            }
            var start = world.Apply(Num(element, "x"), Num(element, "y") + Num(element, "dy"));
            var item = new DrawnItem
            {
                Kind = DrawnKind.Text,
                Fill = paint.Fill,
                Names = names,
                Label = names.FirstOrDefault() ?? "",
                TextOwner = owner,
                Text = content,
                Start = new Pt(start.X, start.Y),
                FontSize = paint.FontSize * world.LengthScale,
                TextLength = SvgGeometry.Number(element.Attribute("textLength")?.Value) * world.LengthScale,
                Angle = world.AngleDegrees
            };
            item.Points = item.TextQuad();
            Items.Add(item);
        }

        static readonly Regex PathToken = new Regex(@"[MmLlHhVvCcSsQqTtAaZz]|-?\d*\.?\d+(?:[eE][-+]?\d+)?", RegexOptions.Compiled);

        /// <summary>
        /// The end point of every command of a path, in canvas pixels. As in a browser, reading stops at the first error.
        /// </summary>
        static List<Pt> ReadPath(string d, SvgAffine world, out double arcRadius)
        {
            arcRadius = 0;
            var result = new List<Pt>();
            if (string.IsNullOrWhiteSpace(d)) return result;
            var tokens = PathToken.Matches(d).Cast<Match>().Select(m => m.Value).ToList();
            double cx = 0, cy = 0, sx = 0, sy = 0;
            char command = ' ';
            int i = 0;
            bool IsNumber(int ix) => ix < tokens.Count && char.IsLetter(tokens[ix][0]) == false;
            double Next() => double.Parse(tokens[i++], CultureInfo.InvariantCulture);
            void Point(double x, double y) { var p = world.Apply(x, y); result.Add(new Pt(p.X, p.Y)); }

            while (i < tokens.Count)
            {
                var start = i;
                if (char.IsLetter(tokens[i][0]))
                {
                    command = tokens[i++][0];
                }
                else if (command == ' ')
                {
                    break;
                }
                var relative = char.IsLower(command);
                double ox = relative ? cx : 0, oy = relative ? cy : 0;
                switch (char.ToUpperInvariant(command))
                {
                    case 'Z':
                        cx = sx; cy = sy;
                        command = ' ';
                        break;
                    case 'M':
                        if (IsNumber(i) == false) return result;
                        cx = ox + Next(); cy = oy + Next(); sx = cx; sy = cy;
                        Point(cx, cy);
                        command = relative ? 'l' : 'L';
                        break;
                    case 'L':
                    case 'T':
                        if (IsNumber(i) == false) return result;
                        cx = ox + Next(); cy = oy + Next();
                        Point(cx, cy);
                        break;
                    case 'H':
                        if (IsNumber(i) == false) return result;
                        cx = ox + Next();
                        Point(cx, cy);
                        break;
                    case 'V':
                        if (IsNumber(i) == false) return result;
                        cy = (relative ? cy : 0) + Next();
                        Point(cx, cy);
                        break;
                    case 'C':
                    case 'S':
                    case 'Q':
                        var pairs = char.ToUpperInvariant(command) == 'C' ? 3 : 2;
                        for (int k = 0; k < pairs; k++)
                        {
                            if (IsNumber(i) == false) return result;
                            var x = ox + Next(); var y = oy + Next();
                            if (k == pairs - 1) { cx = x; cy = y; Point(cx, cy); }
                        }
                        break;
                    case 'A':
                        if (IsNumber(i + 6) == false) return result;
                        var rx = Next(); Next(); Next(); Next(); Next();
                        if (arcRadius == 0) arcRadius = rx * world.LengthScale;
                        cx = ox + Next(); cy = oy + Next();
                        Point(cx, cy);
                        break;
                    default:
                        return result;
                }
                if (i == start)
                {
                    break;
                }
            }
            return result;
        }

        static double Num(XElement e, string attribute) => SvgGeometry.Number(e.Attribute(attribute)?.Value);

        static List<Pt> Map(SvgAffine world, params (double X, double Y)[] points) =>
            points.Select(p => { var m = world.Apply(p.X, p.Y); return new Pt(m.X, m.Y); }).ToList();

        static bool IsSet(string value) => string.IsNullOrWhiteSpace(value) == false && value.Trim() != "inherit";

        static Dictionary<string, string> ParseStyle(string style)
        {
            var result = new Dictionary<string, string>();
            if (string.IsNullOrEmpty(style)) return result;
            foreach (var part in style.Split(';'))
            {
                var ix = part.IndexOf(':');
                if (ix > 0)
                {
                    result[part.Substring(0, ix).Trim()] = part.Substring(ix + 1).Trim();
                }
            }
            return result;
        }

        static string NormalizePaint(string value)
        {
            var v = value.Trim().ToLowerInvariant();
            return v == "transparent" ? "none" : v;
        }
        #endregion
    }
}
