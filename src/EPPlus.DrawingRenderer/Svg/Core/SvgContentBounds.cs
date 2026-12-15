/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  15/12/2026         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.Graphics;
using EPPlusImageRenderer;
using EPPlusImageRenderer.RenderItems;

namespace EPPlus.DrawingRenderer.Svg
{
    /// <summary>
    /// Measures how far the render items reach outside the bounds of the drawing: the geometry, the stroke
    /// (including miter joins and square caps), the outer shadow and the glow.
    /// Text is not measured. The items are measured in the coordinates of the svg, so the transforms of the groups
    /// (translation, rotation, scale and transform origin) are applied as the svg renderer writes them.
    /// </summary>
    internal static class SvgContentBounds
    {
        const int CurveSamples = 16;
        const int ArcSamples = 32;
        const int EllipseSamples = 32;
        const double DefaultMiterLimit = 4D; //The svg default, the miter limit is not set from the drawing.
        /// <summary>
        /// Overflows smaller than this (in points) are ignored, so rounding errors do not make the svg larger.
        /// </summary>
        const double MinOverflow = 0.01;

        /// <summary>
        /// Gets how far the items reach outside a drawing of the size, in points. The drawing is at 0,0 in the coordinates of the items.
        /// </summary>
        internal static SvgOverflow GetOverflow(IEnumerable<Transform> items, double width, double height)
        {
            var ext = new Extents();
            Measure(items, Affine.Identity, ref ext);
            var overflow = new SvgOverflow();
            if (ext.IsEmpty) return overflow;
            overflow.Left = GetOverflow(-ext.MinX);
            overflow.Top = GetOverflow(-ext.MinY);
            overflow.Right = GetOverflow(ext.MaxX - width);
            overflow.Bottom = GetOverflow(ext.MaxY - height);
            return overflow;
        }

        private static double GetOverflow(double value)
        {
            if (double.IsNaN(value) || double.IsInfinity(value) || value < MinOverflow) return 0D;
            return value;
        }

        private static void Measure(IEnumerable<Transform> items, Affine m, ref Extents ext)
        {
            foreach (var t in items)
            {
                if (t is GroupRenderItem group)
                {
                    var gm = m.Multiply(GetGroupMatrix(group));
                    var clip = group.ClipToBounds ? group.ClippingRecangle : null;
                    if (clip != null)
                    {
                        //The children are clipped in the coordinates of the group, see SvgShapeRenderer.PreRenderGroup.
                        var local = new Extents();
                        Measure(group.ChildObjects, Affine.Identity, ref local);
                        var cm = group.ClipMargin;
                        local.Intersect(-cm, -cm, clip.Width + cm, clip.Height + cm);
                        if (local.IsEmpty == false)
                        {
                            ext.AddRect(gm, local.MinX, local.MinY, local.MaxX, local.MaxY, 0D);
                        }
                    }
                    else
                    {
                        Measure(group.ChildObjects, gm, ref ext);
                    }
                }
                else if (t is RenderItem item)
                {
                    MeasureItem(item, m, ref ext);
                }
            }
        }

        /// <summary>
        /// The transform of a group, as written by the SvgGroupRenderer: translate, rotate and scale, applied around the transform origin.
        /// </summary>
        private static Affine GetGroupMatrix(GroupRenderItem g)
        {
            var m = Affine.Translate(g.Left, g.Top);
            var rotation = 0D;
            if (double.IsNaN(g.GroupRotation) == false && g.GroupRotation != 0)
            {
                rotation = g.GroupRotation;
            }
            else if (double.IsNaN(g.LocalRotation) == false && g.LocalRotation != 0)
            {
                rotation = g.LocalRotation;
            }
            if (rotation != 0)
            {
                if (g.RotationPoint != null && g.RotationPoint != g.TranslationOffset)
                {
                    var rp = g.RotationPoint;
                    m = m.Multiply(Affine.Translate(rp.Left, rp.Top)).Multiply(Affine.Rotate(rotation)).Multiply(Affine.Translate(-rp.Left, -rp.Top));
                }
                else
                {
                    m = m.Multiply(Affine.Rotate(rotation));
                }
            }
            if (g.GroupScale != null)
            {
                m = m.Multiply(Affine.Scale(g.GroupScale.X, g.GroupScale.Y));
            }
            if (g.TransformOrigin != null && (g.TransformOrigin.X == 0 && g.TransformOrigin.Y == 0) == false)
            {
                var o = g.TransformOrigin;
                m = Affine.Translate(o.X, o.Y).Multiply(m).Multiply(Affine.Translate(-o.X, -o.Y));
            }
            return m;
        }

        private static void MeasureItem(RenderItem item, Affine m, ref Extents ext)
        {
            var style = item.Style;
            var points = new List<Point>();
            var tips = new List<Point>();
            var strokeWidth = HasStroke(style) ? style.BorderWidth!.Value : 0D;
            if (GetGeometry(item, style, strokeWidth, points, tips) == false) return;

            var scale = m.UniformScale;
            var pad = strokeWidth / 2D * (style.LineCap == LineCap.Square ? Math.Sqrt(2D) : 1D) * scale;

            //The geometry with the stroke.
            var g = new Extents();
            foreach (var p in points)
            {
                m.Apply(p.X, p.Y, out double x, out double y);
                g.Add(x, y, pad);
            }
            foreach (var p in tips)
            {
                m.Apply(p.X, p.Y, out double x, out double y);
                g.Add(x, y, 0D);
            }
            if (g.IsEmpty) return;
            ext.Union(g);

            //The glow is a dilated and blurred copy of the item, which reaches the glow radius outside it.
            if (string.IsNullOrEmpty(style.GlowColor) == false && (style.GlowRadius ?? 0D) > 0D)
            {
                var r = style.GlowRadius!.Value * scale;
                ext.Add(g.MinX, g.MinY, r);
                ext.Add(g.MaxX, g.MaxY, r);
            }

            //The outer shadow is moved by the distance and blurred with a standard deviation of a third of the blur radius, which reaches about the blur radius.
            var shadow = style.OuterShadowEffect;
            if (shadow != null)
            {
                var angle = (shadow.Direction ?? 0D) * Math.PI / 180D;
                var dx = shadow.Distance * Math.Cos(angle);
                var dy = shadow.Distance * Math.Sin(angle);
                var blur = (shadow.BlurRadius ?? 0D) * scale;
                if (shadow.HasTransform && item is RectRenderItem rect)
                {
                    //A scaled or skewed shadow is drawn as a separate rectangle, see SvgRectRenderer.RenderTransformedShadow.
                    var ax = rect.Left + rect.Width * shadow.AlignX;
                    var ay = rect.Top + rect.Height * shadow.AlignY;
                    var sm = m.Multiply(Affine.Translate(ax + dx, ay + dy))
                              .Multiply(Affine.Scale(shadow.ScaleX, shadow.ScaleY))
                              .Multiply(Affine.SkewX(shadow.SkewX))
                              .Multiply(Affine.SkewY(shadow.SkewY))
                              .Multiply(Affine.Translate(-ax, -ay));
                    ext.AddRect(sm, rect.Left, rect.Top, rect.Left + rect.Width, rect.Top + rect.Height, blur);
                }
                else
                {
                    m.ApplyVector(dx, dy, out double wdx, out double wdy);
                    ext.Add(g.MinX + wdx, g.MinY + wdy, blur);
                    ext.Add(g.MaxX + wdx, g.MaxY + wdy, blur);
                }
            }
        }

        private static bool HasStroke(RenderItemStyle style)
        {
            if ((style.BorderWidth ?? 0D) <= 0D) return false;
            if (style.BorderColorSource == PathFillMode.None) return false;
            if (style.BorderGradientFill != null) return true;
            return string.IsNullOrEmpty(style.BorderColor) == false && style.BorderColor != "none";
        }

        /// <summary>
        /// Gets the points of the item in its own coordinates, and the tips of the miter joins of the stroke.
        /// </summary>
        private static bool GetGeometry(RenderItem item, RenderItemStyle style, double strokeWidth, List<Point> points, List<Point> tips)
        {
            switch (item)
            {
                case RectRenderItem rect:
                    var l = rect.Left;
                    var t = rect.Top;
                    var r = rect.Left + rect.Width;
                    var b = rect.Top + rect.Height;
                    var corners = new List<Point> { new Point(l, t), new Point(r, t), new Point(r, b), new Point(l, b) };
                    points.AddRange(corners);
                    if (rect.RoundedCornerRadius <= 0)
                    {
                        AddMiterTips(corners, true, style, strokeWidth, tips);
                    }
                    return true;
                case EllipseRenderItem ellipse:
                    for (int i = 0; i < EllipseSamples; i++)
                    {
                        var a = 2 * Math.PI * i / EllipseSamples;
                        points.Add(new Point(ellipse.Cx + ellipse.Rx * Math.Cos(a), ellipse.Cy + ellipse.Ry * Math.Sin(a)));
                    }
                    return true;
                case LineRenderItem line:
                    points.Add(new Point(line.X1, line.Y1));
                    points.Add(new Point(line.X2, line.Y2));
                    return true;
                case PathRenderItem path:
                    var subPaths = GetSubPaths(path.Commands, out List<bool> closed);
                    for (int i = 0; i < subPaths.Count; i++)
                    {
                        points.AddRange(subPaths[i]);
                        AddMiterTips(subPaths[i], closed[i], style, strokeWidth, tips);
                    }
                    return points.Count > 0;
                default:
                    //Text, references and other items are not measured.
                    return false;
            }
        }

        /// <summary>
        /// Adds the tips of the miter joins that reach further than half the stroke width.
        /// A join is mitered as long as the miter length is within the miter limit, otherwise it is beveled.
        /// </summary>
        private static void AddMiterTips(List<Point> pts, bool closed, RenderItemStyle style, double strokeWidth, List<Point> tips)
        {
            if (strokeWidth <= 0 || pts.Count < 3) return;
            if (style.LineJoin != LineJoin.Miter && style.LineJoin != LineJoin.MiterClip) return;
            var limit = style.StrokeMiterLimit.HasValue && style.StrokeMiterLimit.Value >= 1 ? style.StrokeMiterLimit.Value : DefaultMiterLimit;
            var hw = strokeWidth / 2D;
            var n = pts.Count;
            for (int i = 0; i < n; i++)
            {
                if (closed == false && (i == 0 || i == n - 1)) continue;
                var p = pts[i];
                var prev = pts[(i - 1 + n) % n];
                var next = pts[(i + 1) % n];
                if (Normalize(p.X - prev.X, p.Y - prev.Y, out double d1x, out double d1y) == false) continue;
                if (Normalize(next.X - p.X, next.Y - p.Y, out double d2x, out double d2y) == false) continue;
                //The angle between the segments at the join.
                var cos = -(d1x * d2x + d1y * d2y);
                var sinHalf = Math.Sqrt(Math.Max(0D, (1D - cos) / 2D));
                if (sinHalf < 1E-9) continue;
                var ratio = 1D / sinHalf;
                if (ratio > limit)
                {
                    if (style.LineJoin == LineJoin.Miter) continue;
                    ratio = limit;
                }
                if (Normalize(d1x - d2x, d1y - d2y, out double bx, out double by) == false) continue;
                tips.Add(new Point(p.X + bx * hw * ratio, p.Y + by * hw * ratio));
            }
        }

        private static bool Normalize(double x, double y, out double nx, out double ny)
        {
            var len = Math.Sqrt(x * x + y * y);
            if (len < 1E-9)
            {
                nx = ny = 0;
                return false;
            }
            nx = x / len;
            ny = y / len;
            return true;
        }

        /// <summary>
        /// Gets the sub paths as poly lines. Curves and arcs are sampled. The coordinates are absolute, as the path renderer writes them.
        /// </summary>
        private static List<List<Point>> GetSubPaths(List<PathCommand> commands, out List<bool> closed)
        {
            var result = new List<List<Point>>();
            closed = new List<bool>();
            List<Point>? current = null;
            double cx = 0, cy = 0, sx = 0, sy = 0;
            foreach (var cmd in commands)
            {
                var c = cmd.Coordinates ?? new double[0];
                switch (cmd.Type)
                {
                    case PathCommandType.Move:
                        for (int i = 0; i + 1 < c.Length; i += 2)
                        {
                            cx = c[i]; cy = c[i + 1];
                            if (i == 0)
                            {
                                current = new List<Point>();
                                result.Add(current);
                                closed.Add(false);
                                sx = cx; sy = cy;
                            }
                            current!.Add(new Point(cx, cy));
                        }
                        break;
                    case PathCommandType.Line:
                        for (int i = 0; i + 1 < c.Length; i += 2)
                        {
                            cx = c[i]; cy = c[i + 1];
                            AddPoint(ref current, result, closed, cx, cy);
                        }
                        break;
                    case PathCommandType.HorizontalLine:
                        for (int i = 0; i < c.Length; i++)
                        {
                            cx = c[i];
                            AddPoint(ref current, result, closed, cx, cy);
                        }
                        break;
                    case PathCommandType.VerticalLine:
                        for (int i = 0; i < c.Length; i++)
                        {
                            cy = c[i];
                            AddPoint(ref current, result, closed, cx, cy);
                        }
                        break;
                    case PathCommandType.CubicBézier:
                        for (int i = 0; i + 5 < c.Length; i += 6)
                        {
                            for (int s = 1; s <= CurveSamples; s++)
                            {
                                var t = (double)s / CurveSamples;
                                var u = 1 - t;
                                var x = u * u * u * cx + 3 * u * u * t * c[i] + 3 * u * t * t * c[i + 2] + t * t * t * c[i + 4];
                                var y = u * u * u * cy + 3 * u * u * t * c[i + 1] + 3 * u * t * t * c[i + 3] + t * t * t * c[i + 5];
                                AddPoint(ref current, result, closed, x, y);
                            }
                            cx = c[i + 4]; cy = c[i + 5];
                        }
                        break;
                    case PathCommandType.QuadraticBézier:
                        for (int i = 0; i + 3 < c.Length; i += 4)
                        {
                            for (int s = 1; s <= CurveSamples; s++)
                            {
                                var t = (double)s / CurveSamples;
                                var u = 1 - t;
                                var x = u * u * cx + 2 * u * t * c[i] + t * t * c[i + 2];
                                var y = u * u * cy + 2 * u * t * c[i + 1] + t * t * c[i + 3];
                                AddPoint(ref current, result, closed, x, y);
                            }
                            cx = c[i + 2]; cy = c[i + 3];
                        }
                        break;
                    case PathCommandType.Arc:
                        for (int i = 0; i + 6 < c.Length; i += 7)
                        {
                            SampleArc(ref current, result, closed, cx, cy, c[i], c[i + 1], c[i + 2], c[i + 3] != 0, c[i + 4] != 0, c[i + 5], c[i + 6]);
                            cx = c[i + 5]; cy = c[i + 6];
                        }
                        break;
                    case PathCommandType.End:
                        if (current != null)
                        {
                            closed[closed.Count - 1] = true;
                            //A command after the close starts a new sub path at the start point.
                            current = null;
                        }
                        cx = sx; cy = sy;
                        break;
                }
            }
            //Remove consecutive duplicates and the closing point of closed sub paths, which would give joins without a direction.
            for (int i = 0; i < result.Count; i++)
            {
                var pts = result[i];
                var clean = new List<Point>(pts.Count);
                foreach (var p in pts)
                {
                    if (clean.Count == 0 || Math.Abs(clean[clean.Count - 1].X - p.X) > 1E-9 || Math.Abs(clean[clean.Count - 1].Y - p.Y) > 1E-9)
                    {
                        clean.Add(p);
                    }
                }
                if (closed[i] && clean.Count > 1 && Math.Abs(clean[0].X - clean[clean.Count - 1].X) < 1E-9 && Math.Abs(clean[0].Y - clean[clean.Count - 1].Y) < 1E-9)
                {
                    clean.RemoveAt(clean.Count - 1);
                }
                result[i] = clean;
            }
            return result;
        }

        private static void AddPoint(ref List<Point>? current, List<List<Point>> result, List<bool> closed, double x, double y)
        {
            if (current == null)
            {
                //A drawing command without a move, or after a close, continues from the current point.
                current = new List<Point>();
                result.Add(current);
                closed.Add(false);
            }
            current.Add(new Point(x, y));
        }

        /// <summary>
        /// Samples an elliptical arc in endpoint parameterization, as in the svg specification (appendix B.2.4).
        /// </summary>
        private static void SampleArc(ref List<Point>? current, List<List<Point>> result, List<bool> closed, double x1, double y1, double rx, double ry, double rotation, bool largeArc, bool sweep, double x2, double y2)
        {
            rx = Math.Abs(rx);
            ry = Math.Abs(ry);
            if (rx < 1E-9 || ry < 1E-9)
            {
                AddPoint(ref current, result, closed, x2, y2);
                return;
            }
            var phi = rotation * Math.PI / 180D;
            var cosPhi = Math.Cos(phi);
            var sinPhi = Math.Sin(phi);
            var dx2 = (x1 - x2) / 2D;
            var dy2 = (y1 - y2) / 2D;
            var x1p = cosPhi * dx2 + sinPhi * dy2;
            var y1p = -sinPhi * dx2 + cosPhi * dy2;
            var lambda = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry);
            if (lambda > 1)
            {
                var sq = Math.Sqrt(lambda);
                rx *= sq;
                ry *= sq;
            }
            var num = rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p;
            var den = rx * rx * y1p * y1p + ry * ry * x1p * x1p;
            var coef = den < 1E-12 ? 0D : Math.Sqrt(Math.Max(0D, num / den)) * (largeArc == sweep ? -1D : 1D);
            var cxp = coef * rx * y1p / ry;
            var cyp = -coef * ry * x1p / rx;
            var centerX = cosPhi * cxp - sinPhi * cyp + (x1 + x2) / 2D;
            var centerY = sinPhi * cxp + cosPhi * cyp + (y1 + y2) / 2D;
            var theta1 = VectorAngle(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry);
            var deltaTheta = VectorAngle((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry);
            if (sweep == false && deltaTheta > 0) deltaTheta -= 2 * Math.PI;
            else if (sweep && deltaTheta < 0) deltaTheta += 2 * Math.PI;
            for (int s = 1; s <= ArcSamples; s++)
            {
                var t = theta1 + deltaTheta * s / ArcSamples;
                var x = centerX + rx * Math.Cos(t) * cosPhi - ry * Math.Sin(t) * sinPhi;
                var y = centerY + rx * Math.Cos(t) * sinPhi + ry * Math.Sin(t) * cosPhi;
                AddPoint(ref current, result, closed, x, y);
            }
        }

        private static double VectorAngle(double ux, double uy, double vx, double vy)
        {
            return Math.Atan2(ux * vy - uy * vx, ux * vx + uy * vy);
        }

        private struct Point
        {
            public Point(double x, double y)
            {
                X = x;
                Y = y;
            }
            public double X;
            public double Y;
        }

        /// <summary>
        /// An axis aligned bounding box.
        /// </summary>
        private struct Extents
        {
            bool _hasValue;
            public double MinX, MinY, MaxX, MaxY;
            public bool IsEmpty => _hasValue == false;

            public void Add(double x, double y, double pad)
            {
                if (_hasValue == false)
                {
                    MinX = x - pad; MinY = y - pad; MaxX = x + pad; MaxY = y + pad;
                    _hasValue = true;
                    return;
                }
                MinX = Math.Min(MinX, x - pad);
                MinY = Math.Min(MinY, y - pad);
                MaxX = Math.Max(MaxX, x + pad);
                MaxY = Math.Max(MaxY, y + pad);
            }

            public void Union(Extents other)
            {
                if (other.IsEmpty) return;
                Add(other.MinX, other.MinY, 0D);
                Add(other.MaxX, other.MaxY, 0D);
            }

            /// <summary>
            /// Adds the corners of a rectangle in local coordinates, transformed with the matrix.
            /// </summary>
            public void AddRect(Affine m, double l, double t, double r, double b, double pad)
            {
                m.Apply(l, t, out double x, out double y); Add(x, y, pad);
                m.Apply(r, t, out x, out y); Add(x, y, pad);
                m.Apply(r, b, out x, out y); Add(x, y, pad);
                m.Apply(l, b, out x, out y); Add(x, y, pad);
            }

            public void Intersect(double l, double t, double r, double b)
            {
                if (_hasValue == false) return;
                MinX = Math.Max(MinX, l);
                MinY = Math.Max(MinY, t);
                MaxX = Math.Min(MaxX, r);
                MaxY = Math.Min(MaxY, b);
                if (MinX > MaxX || MinY > MaxY) _hasValue = false;
            }
        }

        /// <summary>
        /// A 2D affine transform, as in svg: x' = a*x + c*y + e, y' = b*x + d*y + f.
        /// </summary>
        private struct Affine
        {
            public double A, B, C, D, E, F;

            public static Affine Identity => new Affine { A = 1, D = 1 };
            public static Affine Translate(double x, double y) => new Affine { A = 1, D = 1, E = x, F = y };
            public static Affine Scale(double x, double y) => new Affine { A = x, D = y };
            public static Affine Rotate(double degrees)
            {
                var r = degrees * Math.PI / 180D;
                var cos = Math.Cos(r);
                var sin = Math.Sin(r);
                return new Affine { A = cos, B = sin, C = -sin, D = cos };
            }
            public static Affine SkewX(double degrees) => new Affine { A = 1, C = Math.Tan(degrees * Math.PI / 180D), D = 1 };
            public static Affine SkewY(double degrees) => new Affine { A = 1, B = Math.Tan(degrees * Math.PI / 180D), D = 1 };

            /// <summary>
            /// Returns this * other, so other is applied first.
            /// </summary>
            public Affine Multiply(Affine o)
            {
                return new Affine
                {
                    A = A * o.A + C * o.B,
                    B = B * o.A + D * o.B,
                    C = A * o.C + C * o.D,
                    D = B * o.C + D * o.D,
                    E = A * o.E + C * o.F + E,
                    F = B * o.E + D * o.F + F
                };
            }

            public void Apply(double x, double y, out double rx, out double ry)
            {
                rx = A * x + C * y + E;
                ry = B * x + D * y + F;
            }

            public void ApplyVector(double x, double y, out double rx, out double ry)
            {
                rx = A * x + C * y;
                ry = B * x + D * y;
            }

            /// <summary>
            /// The scale of lengths, used for the stroke width and blur. Exact for rotation and uniform scale.
            /// </summary>
            public double UniformScale => Math.Sqrt(Math.Abs(A * D - B * C));
        }
    }
}
