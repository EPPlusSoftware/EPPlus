using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTextContainer
{
    /// <summary>
    /// A text snapshot of what an SVG draws, and the comparison of two snapshots.
    ///
    /// A snapshot has one line per drawn element, in drawing order. Every position is in canvas pixels, after all transforms,
    /// so how the groups are nested, named or split up does not matter, only where things end up:
    /// - canvas: the width, height and viewBox of the svg element.
    /// - rect: its four corners (so a rotation shows, not only the bounds), and the corner radius.
    /// - line: its two end points.
    /// - ellipse/circle: the centre and the two axis vectors.
    /// - path, polyline, polygon: every point the path goes through, control points included.
    /// - text: each text run (tspan, or text directly in a text element): the text, where its baseline starts,
    ///   font size, family, weight and style, the text length and its rotation.
    /// Each line ends with the paint (fill and stroke with width and opacity, inherited from the groups), whether a filter is applied,
    /// and the clip region in canvas pixels.
    ///
    /// Not in the snapshot: definitions (defs, clip paths, masks, filters, gradients), embedded fonts, titles, ids and
    /// data-name attributes, and elements that draw nothing (no visible fill or stroke). The random id prefix and
    /// the random prefix of embedded font names ("ABCDEF+Carlito") are removed.
    /// The nearest data-name is written after a tab and "#" as a label, to say which element a line is. It is not compared.
    /// </summary>
    internal static class SvgGeometrySnapshot
    {
        /// <summary>
        /// Numbers may differ by this much (pixels, or the unit of the value). Snapshots are written with two decimals.
        /// </summary>
        internal const double Tolerance = 0.02;
        const int MaxReportedDifferences = 25;
        const string LabelSeparator = "\t# ";

        static readonly Regex IdPrefix = new Regex(@"\be[0-9a-f]{8}_", RegexOptions.Compiled);
        static readonly Regex FontSubsetPrefix = new Regex(@"\b[A-Z]{6}\+", RegexOptions.Compiled);
        static readonly HashSet<string> NotDrawn = new HashSet<string>
        {
            "defs", "clipPath", "mask", "filter", "title", "desc", "metadata", "style", "script",
            "linearGradient", "radialGradient", "pattern", "marker", "symbol"
        };

        #region Creating a snapshot
        /// <summary>
        /// Creates the snapshot of an SVG document.
        /// </summary>
        public static string Create(string svg, string description = null)
        {
            var root = XDocument.Parse(svg, LoadOptions.PreserveWhitespace).Root;
            var walker = new Walker(root);
            var sb = new StringBuilder();
            sb.Append("# SVG geometry snapshot").Append(description == null ? "" : " of " + description).Append(".\r\n");
            sb.Append("# One line per drawn element, in drawing order, in canvas pixels after all transforms. See SvgGeometrySnapshot.\r\n");
            sb.Append("# To accept a new output on purpose, run the tests with the environment variable ")
              .Append(SvgGeometrySnapshotTests.UpdateVariable).Append("=1.\r\n");
            sb.Append("# Text after a tab and # is a label and is not compared.\r\n");
            foreach (var line in walker.Lines)
            {
                sb.Append(line).Append("\r\n");
            }
            return sb.ToString();
        }

        /// <summary>
        /// The paint and font an element gets from itself and its groups.
        /// </summary>
        sealed class Paint
        {
            public string Fill = "black";
            public double FillOpacity = 1;
            public string Stroke = "none";
            public double StrokeWidth = 1;
            public double StrokeOpacity = 1;
            public double Opacity = 1;
            public string FontFamily = "";
            public double FontSize = 16;
            public string FontWeight = "normal";
            public string FontStyle = "normal";
            public bool Filter;

            public Paint Inherit(XElement element)
            {
                var style = ParseStyle(element.Attribute("style")?.Value);
                string Get(string name)
                {
                    if (style.TryGetValue(name, out var v)) return v;
                    return element.Attribute(name)?.Value;
                }
                var p = (Paint)MemberwiseClone();
                var value = Get("fill"); if (IsSet(value)) p.Fill = NormalizePaint(value);
                value = Get("fill-opacity"); if (IsSet(value)) p.FillOpacity = ParseOpacity(value);
                value = Get("stroke"); if (IsSet(value)) p.Stroke = NormalizePaint(value);
                value = Get("stroke-width"); if (IsSet(value)) p.StrokeWidth = SvgGeometry.Number(value);
                value = Get("stroke-opacity"); if (IsSet(value)) p.StrokeOpacity = ParseOpacity(value);
                value = Get("opacity"); if (IsSet(value)) p.Opacity *= ParseOpacity(value);
                value = Get("font-family"); if (IsSet(value)) p.FontFamily = NormalizeFontFamily(value);
                value = Get("font-size"); if (IsSet(value)) p.FontSize = SvgGeometry.Number(value);
                value = Get("font-weight"); if (IsSet(value)) p.FontWeight = NormalizeFontWeight(value);
                value = Get("font-style"); if (IsSet(value)) p.FontStyle = value.Trim().ToLowerInvariant();
                if (IsSet(Get("filter")) && Get("filter").Trim() != "none") p.Filter = true;
                return p;
            }

            public bool HasVisibleFill => Fill != "none" && FillOpacity * Opacity > 0;

            public bool HasVisibleStroke => Stroke != "none" && StrokeWidth > 0 && StrokeOpacity * Opacity > 0;

            /// <summary>
            /// The paint part of a line, or null if the element draws nothing.
            /// </summary>
            public string Describe(SvgAffine world, bool hasArea)
            {
                var parts = new List<string>();
                if (hasArea && HasVisibleFill)
                {
                    parts.Add("fill=" + Fill + OpacitySuffix(FillOpacity * Opacity));
                }
                if (HasVisibleStroke)
                {
                    parts.Add("stroke=" + Stroke + "/" + N(StrokeWidth * world.LengthScale) + OpacitySuffix(StrokeOpacity * Opacity));
                }
                if (parts.Count == 0)
                {
                    return null;
                }
                if (Filter)
                {
                    parts.Add("filter");
                }
                return string.Join(" ", parts);
            }

            static string OpacitySuffix(double opacity) => opacity < 0.995 ? "@" + N(opacity) : "";
        }

        /// <summary>
        /// A clip region in canvas pixels.
        /// </summary>
        sealed class Clip
        {
            public double Left, Top, Right, Bottom;

            public static Clip Intersect(Clip a, Clip b)
            {
                if (a == null) return b;
                if (b == null) return a;
                return new Clip
                {
                    Left = Math.Max(a.Left, b.Left),
                    Top = Math.Max(a.Top, b.Top),
                    Right = Math.Min(a.Right, b.Right),
                    Bottom = Math.Min(a.Bottom, b.Bottom)
                };
            }

            public override string ToString() => $"clip=[{N(Left)},{N(Top)},{N(Right)},{N(Bottom)}]";
        }

        sealed class Walker
        {
            readonly Dictionary<string, XElement> _byId = new Dictionary<string, XElement>();
            public readonly List<string> Lines = new List<string>();

            public Walker(XElement root)
            {
                foreach (var e in root.DescendantsAndSelf())
                {
                    var id = e.Attribute("id")?.Value;
                    if (id != null && _byId.ContainsKey(id) == false)
                    {
                        _byId.Add(id, e);
                    }
                }
                var vb = SvgGeometry.Numbers(root.Attribute("viewBox")?.Value);
                Lines.Add($"canvas width={N(SvgGeometry.Number(root.Attribute("width")?.Value))} height={N(SvgGeometry.Number(root.Attribute("height")?.Value))}" +
                          (vb.Count == 4 ? $" viewBox=({N(vb[0])},{N(vb[1])},{N(vb[2])},{N(vb[3])})" : ""));
                var rootPaint = new Paint().Inherit(root);
                foreach (var child in root.Elements())
                {
                    Visit(child, SvgAffine.Identity, rootPaint, null, "", 0);
                }
            }

            void Visit(XElement element, SvgAffine parentWorld, Paint parentPaint, Clip parentClip, string parentLabel, int depth)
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
                var clip = Clip.Intersect(parentClip, ClipOf(element, world));
                var label = element.Attribute("data-name")?.Value ?? parentLabel;

                switch (name)
                {
                    case "g":
                    case "a":
                    case "svg":
                    case "switch":
                        foreach (var child in element.Elements())
                        {
                            Visit(child, world, paint, clip, label, depth + 1);
                        }
                        break;
                    case "use":
                        var href = element.Attributes().FirstOrDefault(a => a.Name.LocalName == "href")?.Value;
                        if (href != null && href.StartsWith("#") && _byId.TryGetValue(href.Substring(1), out var target))
                        {
                            var x = SvgGeometry.Number(element.Attribute("x")?.Value);
                            var y = SvgGeometry.Number(element.Attribute("y")?.Value);
                            Visit(target, world.Then(SvgAffine.Translate(x, y)), paint, clip, label, depth + 1);
                        }
                        break;
                    case "rect":
                        AddRect(element, world, paint, clip, label);
                        break;
                    case "line":
                        AddShape("line " + Points(world,
                            (Num(element, "x1"), Num(element, "y1")), (Num(element, "x2"), Num(element, "y2"))), world, paint, clip, label, false);
                        break;
                    case "circle":
                    case "ellipse":
                        AddEllipse(element, name, world, paint, clip, label);
                        break;
                    case "path":
                        var path = DescribePath(element.Attribute("d")?.Value, world);
                        if (path != null) AddShape("path " + path, world, paint, clip, label, true);
                        break;
                    case "polyline":
                    case "polygon":
                        var n = SvgGeometry.Numbers(element.Attribute("points")?.Value);
                        var pts = new List<(double, double)>();
                        for (int i = 0; i + 1 < n.Count; i += 2) pts.Add((n[i], n[i + 1]));
                        if (pts.Count > 0) AddShape(name + " " + Points(world, pts.ToArray()), world, paint, clip, label, true);
                        break;
                    case "text":
                        AddText(element, world, paint, clip, label, depth);
                        break;
                }
            }

            Clip ClipOf(XElement element, SvgAffine world)
            {
                var reference = element.Attribute("clip-path")?.Value;
                if (reference == null) return null;
                var m = Regex.Match(reference, @"url\(\s*#([^)\s]+)\s*\)");
                if (m.Success == false || _byId.TryGetValue(m.Groups[1].Value, out var clipPath) == false) return null;

                var points = new List<(double X, double Y)>();
                foreach (var shape in clipPath.Elements())
                {
                    var local = world.Then(SvgGeometry.LocalTransform(shape));
                    switch (shape.Name.LocalName)
                    {
                        case "rect":
                            var x = Num(shape, "x"); var y = Num(shape, "y"); var w = Num(shape, "width"); var h = Num(shape, "height");
                            points.Add(local.Apply(x, y)); points.Add(local.Apply(x + w, y));
                            points.Add(local.Apply(x, y + h)); points.Add(local.Apply(x + w, y + h));
                            break;
                        case "circle":
                        case "ellipse":
                            var cx = Num(shape, "cx"); var cy = Num(shape, "cy");
                            var rx = shape.Attribute("r") != null ? Num(shape, "r") : Num(shape, "rx");
                            var ry = shape.Attribute("r") != null ? Num(shape, "r") : Num(shape, "ry");
                            points.Add(local.Apply(cx - rx, cy - ry)); points.Add(local.Apply(cx + rx, cy - ry));
                            points.Add(local.Apply(cx - rx, cy + ry)); points.Add(local.Apply(cx + rx, cy + ry));
                            break;
                        default:
                            //Other clip shapes (paths) are not measured: the clip is not written for them.
                            return null;
                    }
                }
                if (points.Count == 0) return null;
                return new Clip { Left = points.Min(p => p.X), Top = points.Min(p => p.Y), Right = points.Max(p => p.X), Bottom = points.Max(p => p.Y) };
            }

            void AddShape(string geometry, SvgAffine world, Paint paint, Clip clip, string label, bool hasArea)
            {
                var paintText = paint.Describe(world, hasArea);
                if (paintText == null)
                {
                    return;
                }
                Lines.Add(geometry + " " + paintText + (clip == null ? "" : " " + clip) + LabelSeparator + Escape(label));
            }

            void AddRect(XElement e, SvgAffine world, Paint paint, Clip clip, string label)
            {
                var x = Num(e, "x"); var y = Num(e, "y"); var w = Num(e, "width"); var h = Num(e, "height");
                if (w <= 0 || h <= 0)
                {
                    return;
                }
                var rx = e.Attribute("rx") != null ? Num(e, "rx") : Num(e, "ry");
                var geometry = "rect " + Points(world, (x, y), (x + w, y), (x + w, y + h), (x, y + h)) +
                               (rx > 0 ? " r=" + N(rx * world.LengthScale) : "");
                AddShape(geometry, world, paint, clip, label, true);
            }

            void AddEllipse(XElement e, string name, SvgAffine world, Paint paint, Clip clip, string label)
            {
                var cx = Num(e, "cx"); var cy = Num(e, "cy");
                var rx = name == "circle" ? Num(e, "r") : Num(e, "rx");
                var ry = name == "circle" ? Num(e, "r") : Num(e, "ry");
                if (rx <= 0 || ry <= 0)
                {
                    return;
                }
                var c = world.Apply(cx, cy);
                var ax = world.ApplyLinear(rx, 0);
                var ay = world.ApplyLinear(0, ry);
                AddShape($"ellipse c={P(c)} ax={P(ax)} ay={P(ay)}", world, paint, clip, label, true);
            }

            void AddText(XElement text, SvgAffine world, Paint paint, Clip clip, string label, int depth)
            {
                //Text directly in the text element, drawn at the text element's x and y.
                var direct = string.Concat(text.Nodes().OfType<XText>().Select(t => t.Value));
                if (string.IsNullOrWhiteSpace(direct) == false)
                {
                    AddRun(direct, text, Num(text, "x"), Num(text, "y") + Num(text, "dy"), text.Attribute("x") != null, world, paint, clip, label);
                }
                foreach (var span in text.Elements().Where(s => s.Name.LocalName == "tspan"))
                {
                    AddSpan(span, world, paint, clip, label, depth + 1);
                }
            }

            void AddSpan(XElement span, SvgAffine world, Paint parentPaint, Clip clip, string parentLabel, int depth)
            {
                if (depth > 64) return;
                var paint = parentPaint.Inherit(span);
                var label = span.Attribute("data-name")?.Value ?? parentLabel;
                var children = span.Elements().Where(s => s.Name.LocalName == "tspan").ToList();
                var hasPosition = span.Attribute("x") != null;
                if (children.Count == 0)
                {
                    AddRun(span.Value, span, Num(span, "x"), Num(span, "y") + Num(span, "dy"), hasPosition, world, paint, clip, label);
                    return;
                }
                var direct = string.Concat(span.Nodes().OfType<XText>().Select(t => t.Value));
                if (string.IsNullOrWhiteSpace(direct) == false)
                {
                    AddRun(direct, span, Num(span, "x"), Num(span, "y") + Num(span, "dy"), hasPosition, world, paint, clip, label);
                }
                foreach (var child in children)
                {
                    AddSpan(child, world, paint, clip, label, depth + 1);
                }
            }

            void AddRun(string content, XElement element, double x, double y, bool hasPosition, SvgAffine world, Paint paint, Clip clip, string label)
            {
                if (paint.HasVisibleFill == false && paint.HasVisibleStroke == false)
                {
                    return;
                }
                var sb = new StringBuilder();
                sb.Append("text \"").Append(Escape(content)).Append("\" at ");
                sb.Append(hasPosition ? P(world.Apply(x, y)) : "(continued)");
                sb.Append(" size=").Append(N(paint.FontSize * world.LengthScale));
                sb.Append(" family=").Append(paint.FontFamily);
                sb.Append(" weight=").Append(paint.FontWeight);
                if (paint.FontStyle != "normal") sb.Append(" style=").Append(paint.FontStyle);
                var length = element.Attribute("textLength");
                if (length != null) sb.Append(" length=").Append(N(SvgGeometry.Number(length.Value) * world.LengthScale));
                var angle = world.AngleDegrees;
                if (Math.Abs(angle) > 0.005) sb.Append(" rot=").Append(N(angle));
                AddShape(sb.ToString(), world, paint, clip, label, true);
            }
        }

        static readonly Regex PathToken = new Regex(@"[MmLlHhVvCcSsQqTtAaZz]|-?\d*\.?\d+(?:[eE][-+]?\d+)?", RegexOptions.Compiled);

        /// <summary>
        /// The path as its commands with every point (control points included) in canvas pixels.
        /// Relative commands are made absolute; H and V become L. Arcs keep their radii (scaled) and flags.
        /// As in a browser, reading stops at the first error (such as numbers after Z) and what was read so far is kept.
        /// </summary>
        static string DescribePath(string d, SvgAffine world)
        {
            if (string.IsNullOrWhiteSpace(d)) return null;
            var tokens = PathToken.Matches(d).Cast<Match>().Select(m => m.Value).ToList();
            var sb = new StringBuilder();
            double cx = 0, cy = 0, sx = 0, sy = 0;
            char command = ' ';
            int i = 0;
            bool IsNumber(int ix) => ix < tokens.Count && char.IsLetter(tokens[ix][0]) == false;
            double Next() => double.Parse(tokens[i++], CultureInfo.InvariantCulture);
            void Point(double x, double y) => sb.Append(P(world.Apply(x, y)));

            while (i < tokens.Count)
            {
                var start = i;
                if (char.IsLetter(tokens[i][0]))
                {
                    command = tokens[i++][0];
                }
                else if (command == ' ')
                {
                    //Numbers without a command (e.g. after Z): an error, so the rest is not drawn.
                    break;
                }
                var relative = char.IsLower(command);
                double ox = relative ? cx : 0, oy = relative ? cy : 0;
                switch (char.ToUpperInvariant(command))
                {
                    case 'Z':
                        sb.Append(" Z");
                        cx = sx; cy = sy;
                        command = ' '; //Z takes no numbers.
                        break;
                    case 'M':
                        if (IsNumber(i) == false) return Done(sb);
                        cx = ox + Next(); cy = oy + Next(); sx = cx; sy = cy;
                        sb.Append(" M"); Point(cx, cy);
                        command = relative ? 'l' : 'L'; //Further pairs are lines.
                        break;
                    case 'L':
                    case 'T':
                        if (IsNumber(i) == false) return Done(sb);
                        cx = ox + Next(); cy = oy + Next();
                        sb.Append(' ').Append(char.ToUpperInvariant(command)); Point(cx, cy);
                        break;
                    case 'H':
                        if (IsNumber(i) == false) return Done(sb);
                        cx = ox + Next();
                        sb.Append(" L"); Point(cx, cy);
                        break;
                    case 'V':
                        if (IsNumber(i) == false) return Done(sb);
                        cy = (relative ? cy : 0) + Next();
                        sb.Append(" L"); Point(cx, cy);
                        break;
                    case 'C':
                    case 'S':
                    case 'Q':
                        var pairs = char.ToUpperInvariant(command) == 'C' ? 3 : 2;
                        sb.Append(' ').Append(char.ToUpperInvariant(command));
                        for (int k = 0; k < pairs; k++)
                        {
                            if (IsNumber(i) == false) return Done(sb);
                            var x = ox + Next(); var y = oy + Next();
                            Point(x, y);
                            if (k == pairs - 1) { cx = x; cy = y; }
                        }
                        break;
                    case 'A':
                        if (IsNumber(i + 6) == false) return Done(sb);
                        var rx = Next(); var ry = Next(); var rotation = Next(); var large = Next(); var sweep = Next();
                        cx = ox + Next(); cy = oy + Next();
                        sb.Append($" A[{N(rx * world.LengthScale)},{N(ry * world.LengthScale)},{N(rotation + world.AngleDegrees)},{N(large)},{N(sweep)}]");
                        Point(cx, cy);
                        break;
                    default:
                        return null;
                }
                if (i == start)
                {
                    break; //Nothing was read: stop rather than loop.
                }
            }
            return sb.Length == 0 ? null : sb.ToString().TrimStart();
        }

        static string Done(StringBuilder sb) => sb.Length == 0 ? null : sb.ToString().TrimStart();

        static double Num(XElement e, string attribute) => SvgGeometry.Number(e.Attribute(attribute)?.Value);

        static string Points(SvgAffine world, params (double X, double Y)[] points)
        {
            return string.Join(" ", points.Select(p => P(world.Apply(p.X, p.Y))));
        }

        static string P((double X, double Y) p) => "(" + N(p.X) + "," + N(p.Y) + ")";

        /// <summary>
        /// A number with at most two decimals and no negative zero.
        /// </summary>
        static string N(double value)
        {
            var rounded = Math.Round(value, 2, MidpointRounding.AwayFromZero);
            if (rounded == 0) rounded = 0;
            return rounded.ToString("0.##", CultureInfo.InvariantCulture);
        }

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
            var v = IdPrefix.Replace(value.Trim(), "").ToLowerInvariant();
            return v == "transparent" ? "none" : v;
        }

        static double ParseOpacity(string value)
        {
            var v = value.Trim();
            var n = SvgGeometry.Number(v);
            return v.EndsWith("%") ? n / 100d : n;
        }

        static string NormalizeFontFamily(string value)
        {
            var v = FontSubsetPrefix.Replace(value, "");
            return Regex.Replace(v, @"\s*,\s*", ",").Trim();
        }

        static string NormalizeFontWeight(string value)
        {
            var v = value.Trim().ToLowerInvariant();
            if (v == "bold" || v == "bolder") return "bold";
            if (double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out var n)) return n >= 600 ? "bold" : "normal";
            return v;
        }

        static string Escape(string value)
        {
            return value.Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", "\\r").Replace("\n", "\\n").Replace("\t", "\\t");
        }
        #endregion

        #region Comparing snapshots
        internal sealed class Entry
        {
            public int LineNumber;
            public string Geometry;
            public string Label;
            public string Kind;
            public List<string> Tokens;

            public string Describe() => $"{Kind}{(string.IsNullOrEmpty(Label) ? "" : " '" + Label + "'")} (line {LineNumber})";
        }

        static readonly Regex Token = new Regex("\"(?:[^\"\\\\]|\\\\.)*\"|#[0-9a-fA-F]{3,8}\\b|-?\\d*\\.?\\d+(?:[eE][-+]?\\d+)?|[^\"\\d#-]+|[#-]", RegexOptions.Compiled);
        static readonly Regex PointPattern = new Regex(@"\((-?[\d.]+),(-?[\d.]+)\)", RegexOptions.Compiled);

        internal static List<Entry> Parse(string snapshot)
        {
            var result = new List<Entry>();
            var lines = snapshot.Replace("\r\n", "\n").Split('\n');
            for (int i = 0; i < lines.Length; i++)
            {
                var line = lines[i];
                if (line.Length == 0 || line.StartsWith("#")) continue;
                var ix = line.LastIndexOf(LabelSeparator, StringComparison.Ordinal);
                var geometry = ix >= 0 ? line.Substring(0, ix) : line;
                var label = ix >= 0 ? line.Substring(ix + LabelSeparator.Length) : "";
                var space = geometry.IndexOf(' ');
                result.Add(new Entry
                {
                    LineNumber = i + 1,
                    Geometry = geometry,
                    Label = label,
                    Kind = space > 0 ? geometry.Substring(0, space) : geometry,
                    Tokens = Token.Matches(geometry).Cast<Match>().Select(m => m.Value).ToList()
                });
            }
            return result;
        }

        static bool IsNumber(string token, out double value)
        {
            value = 0;
            if (token.Length == 0 || char.IsDigit(token[token.Length - 1]) == false)
            {
                return false;
            }
            return double.TryParse(token, NumberStyles.Float, CultureInfo.InvariantCulture, out value);
        }

        static bool Same(Entry a, Entry b)
        {
            if (a.Tokens.Count != b.Tokens.Count) return false;
            for (int i = 0; i < a.Tokens.Count; i++)
            {
                var x = a.Tokens[i];
                var y = b.Tokens[i];
                if (x == y) continue;
                if (IsNumber(x, out var nx) && IsNumber(y, out var ny) && Math.Abs(nx - ny) <= Tolerance) continue;
                return false;
            }
            return true;
        }

        /// <summary>
        /// Compares two snapshots. Elements are lined up as in a text diff, so an added or removed element is reported once
        /// and the elements after it are still compared with each other.
        /// </summary>
        /// <returns>A report of the differences, or null if the snapshots are the same.</returns>
        public static string Compare(string expected, string actual)
        {
            var e = Parse(expected);
            var a = Parse(actual);

            //Longest common subsequence of equal elements.
            var lcs = new int[e.Count + 1, a.Count + 1];
            for (int i = e.Count - 1; i >= 0; i--)
            {
                for (int j = a.Count - 1; j >= 0; j--)
                {
                    lcs[i, j] = Same(e[i], a[j]) ? lcs[i + 1, j + 1] + 1 : Math.Max(lcs[i + 1, j], lcs[i, j + 1]);
                }
            }

            var report = new List<string>();
            var removed = new List<Entry>();
            var inserted = new List<Entry>();
            int ei = 0, ai = 0;
            while (ei < e.Count || ai < a.Count)
            {
                if (ei < e.Count && ai < a.Count && Same(e[ei], a[ai]))
                {
                    Flush(removed, inserted, report);
                    ei++; ai++;
                }
                else if (ai < a.Count && (ei == e.Count || lcs[ei, ai + 1] >= lcs[ei + 1, ai]))
                {
                    inserted.Add(a[ai++]);
                }
                else
                {
                    removed.Add(e[ei++]);
                }
            }
            Flush(removed, inserted, report);

            if (report.Count == 0)
            {
                return null;
            }
            var listed = report.Take(MaxReportedDifferences).ToList();
            var more = report.Count > listed.Count ? $"{Environment.NewLine}... and {report.Count - listed.Count} more." : "";
            return $"{report.Count} difference(s) in what is drawn ({e.Count} elements expected, {a.Count} drawn):{Environment.NewLine}" +
                   string.Join(Environment.NewLine, listed) + more;
        }

        /// <summary>
        /// Reports a block of removed and inserted elements. Elements of the same kind at the same place are reported as changed.
        /// </summary>
        static void Flush(List<Entry> removed, List<Entry> inserted, List<string> report)
        {
            int ri = 0, ii = 0;
            while (ri < removed.Count && ii < inserted.Count)
            {
                if (removed[ri].Kind == inserted[ii].Kind)
                {
                    report.Add($"changed  {removed[ri].Describe()} -> line {inserted[ii].LineNumber}: {DescribeChange(removed[ri], inserted[ii])}");
                    ri++; ii++;
                }
                else if (removed.Count - ri >= inserted.Count - ii)
                {
                    report.Add($"removed  {removed[ri].Describe()}: {Shorten(removed[ri].Geometry)}");
                    ri++;
                }
                else
                {
                    report.Add($"inserted {inserted[ii].Describe()}: {Shorten(inserted[ii].Geometry)}");
                    ii++;
                }
            }
            for (; ri < removed.Count; ri++) report.Add($"removed  {removed[ri].Describe()}: {Shorten(removed[ri].Geometry)}");
            for (; ii < inserted.Count; ii++) report.Add($"inserted {inserted[ii].Describe()}: {Shorten(inserted[ii].Geometry)}");
            removed.Clear();
            inserted.Clear();
        }

        static string DescribeChange(Entry before, Entry after)
        {
            var pb = PointPattern.Matches(before.Geometry).Cast<Match>().ToList();
            var pa = PointPattern.Matches(after.Geometry).Cast<Match>().ToList();
            var withoutPointsBefore = PointPattern.Replace(before.Geometry, "()");
            var withoutPointsAfter = PointPattern.Replace(after.Geometry, "()");
            if (pb.Count > 0 && pb.Count == pa.Count && Same(Parse(withoutPointsBefore)[0], Parse(withoutPointsAfter)[0]))
            {
                //Only the points changed. If they all moved by the same amount, say so.
                var dx = new List<double>();
                var dy = new List<double>();
                for (int i = 0; i < pb.Count; i++)
                {
                    dx.Add(double.Parse(pa[i].Groups[1].Value, CultureInfo.InvariantCulture) - double.Parse(pb[i].Groups[1].Value, CultureInfo.InvariantCulture));
                    dy.Add(double.Parse(pa[i].Groups[2].Value, CultureInfo.InvariantCulture) - double.Parse(pb[i].Groups[2].Value, CultureInfo.InvariantCulture));
                }
                if (dx.Max() - dx.Min() <= Tolerance * 2 && dy.Max() - dy.Min() <= Tolerance * 2)
                {
                    return $"moved by ({N(dx.Average())}, {N(dy.Average())})px";
                }
                return $"reshaped: {Shorten(before.Geometry)} -> {Shorten(after.Geometry)}";
            }
            if (before.Tokens.Count == after.Tokens.Count)
            {
                var changes = new List<string>();
                for (int i = 0; i < before.Tokens.Count && changes.Count < 3; i++)
                {
                    var x = before.Tokens[i];
                    var y = after.Tokens[i];
                    if (x == y) continue;
                    if (IsNumber(x, out var nx) && IsNumber(y, out var ny) && Math.Abs(nx - ny) <= Tolerance) continue;
                    var context = i > 0 ? before.Tokens[i - 1].Trim() : "";
                    changes.Add($"{context}{Shorten(x.Trim())} -> {Shorten(y.Trim())}");
                }
                return string.Join("; ", changes);
            }
            return $"{Shorten(before.Geometry)} -> {Shorten(after.Geometry)}";
        }

        static string Shorten(string s) => s.Length > 160 ? s.Substring(0, 160) + "..." : s;
        #endregion
    }
}
