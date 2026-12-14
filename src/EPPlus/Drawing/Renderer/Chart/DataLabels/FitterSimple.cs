using EPPlus.Graphics.Geometry;
using System;
using System.Collections.Generic;
using System.Linq;

namespace OfficeOpenXml.Drawing.Renderer.Chart.DataLabels
{
    public readonly struct TestLine
    {
        public Vector2 Start { get; }

        public Vector2 End { get; }


        public TestLine(Vector2 start, Vector2 end)
        {
            Start = start;
            End = end;
        }
    }

    public readonly struct RectFitResult2
    {
        public bool Fits { get; }
        public double CenterX { get; }
        public double CenterY { get; }
        public double DistanceToArcMidpoint { get; }

        public TestLine WidthLine { get; }

        public TestLine HeightLine { get; }

        public RectFitResult2(bool fits, double centerX, double centerY, double distanceToArcMidpoint, TestLine widthLine, TestLine heightLine)
        {
            Fits = fits;
            CenterX = centerX;
            CenterY = centerY;
            DistanceToArcMidpoint = distanceToArcMidpoint;

            WidthLine = widthLine;
            HeightLine = heightLine;
        }
    }
    /// <summary>
    /// Pie-sector geometry for label placement (simple version: label slides along the bisector).
    ///
    /// wLine / hLine: closed-form widest horizontal and tallest vertical line inside the sector.
    ///
    ///   Take a horizontal line at distance d = r*sin(phi) from the centre, on the side of one half-plane.
    ///   Let the sector's part in that half-plane be the angle interval [a, b] (0 &lt;= a &lt;= b &lt;= 180),
    ///   and measure each boundary ray's elevation from the horizontal axis: alpha = a, beta = 180 - b.
    ///   With p = min(alpha, beta) and q = max(alpha, beta), the line length L(phi) is:
    ///     phi &lt; p        both ends on rays      L = r sin(phi)(cot alpha + cot beta)   increasing
    ///     p &lt;= phi &lt; q   one ray, one arc       L = r (cos(phi) + sin(phi) cot q)       peaks at phi = 90 - q
    ///     phi &gt;= q       both ends on the arc   L = 2r cos(phi)                         decreasing
    ///   So the optimum is simply  phi* = clamp(90 - q, p, q).
    ///
    /// Fits / CenterX / CenterY: an axis-aligned textWidth x textHeight rectangle.
    ///   The centre slides from the arc midpoint straight toward the circle centre, c(t) = M + t(C - M).
    ///   Every corner must stay inside the circle (quadratic in t) and on the inner side of each edge
    ///   (linear in t). Each test gives a range of t; the smallest t all ranges share is the answer.
    /// </summary>
    internal static class FitterSimple
    {
        const double Eps = 1e-9;

        public static double GetWidestLineWidth(double radius,
            double startDegrees,
            double endDegrees, double cx,
            double cy)
        {
            double sweep = Math.Min(Math.Abs(endDegrees - startDegrees), 360d);
            double start = Normalize(Math.Min(startDegrees, endDegrees));

            var wLine = WidestLine(radius, start, sweep, 0d, cx, cy);

            return wLine.End.X - wLine.Start.X;
        }
        /// <summary>NOTE: endDegrees is NOT the sweep. It is start + sweep.</summary>
        public static RectFitResult2 FindBestFit(
            double radius,
            double startDegrees,
            double endDegrees,
            double textWidth,
            double textHeight,
            double cx,
            double cy)
        {
            double sweep = Math.Min(Math.Abs(endDegrees - startDegrees), 360d);
            double start = Normalize(Math.Min(startDegrees, endDegrees));

            var wLine = WidestLine(radius, start, sweep, 0d, cx, cy);
            var hLine = WidestLine(radius, Normalize(start - 90d), sweep, 90d, cx, cy);

            // Necessary condition: the rectangle's edges are lines inside the sector.
            if (textWidth > Length(wLine) + Eps || textHeight > Length(hLine) + Eps)
            {
                return NoFit(wLine, hLine);
            }

            return FitAlongBisector(radius, start, sweep, textWidth, textHeight, cx, cy, wLine, hLine);
        }

        /// <summary>
        /// Slides the rectangle centre from the arc midpoint toward the circle centre and returns the
        /// first position (smallest t) where the whole rectangle is inside the sector.
        /// start / sweep are already normalized.
        /// </summary>
        static RectFitResult2 FitAlongBisector(
            double radius, double start, double sweep,
            double textWidth, double textHeight,
            double cx, double cy,
            TestLine wLine, TestLine hLine)
        {
            double midRad = ToRad(start + sweep * 0.5d);
            double mx = cx + radius * Math.Cos(midRad);
            double my = cy + radius * Math.Sin(midRad);
            double dx = cx - mx, dy = cy - my;

            double edgeA = start, edgeB = start + sweep;
            bool hasEdges = sweep < 360d - Eps;
            if (sweep > 180d)
            {
                double midDeg = start + sweep * 0.5d;
                edgeA = midDeg - 90d;
                edgeB = midDeg + 90d;
            }

            double tLo = 0d, tHi = 1d;
            for (int i = 0; i < 4; i++)
            {
                double ox = (i & 1) == 0 ? -textWidth * 0.5d : textWidth * 0.5d;
                double oy = (i & 2) == 0 ? -textHeight * 0.5d : textHeight * 0.5d;

                double ax = mx + ox - cx, ay = my + oy - cy;

                double qa = dx * dx + dy * dy;
                double qb = 2d * (ax * dx + ay * dy);
                double qc = ax * ax + ay * ay - radius * radius;
                double disc = qb * qb - 4d * qa * qc;
                if (disc < 0) return NoFit(wLine, hLine);
                double sq = Math.Sqrt(disc);
                tLo = Math.Max(tLo, (-qb - sq) / (2d * qa));
                tHi = Math.Min(tHi, (-qb + sq) / (2d * qa));

                if (hasEdges)
                {
                    LimitBySide(edgeA, +1d, ax, ay, dx, dy, ref tLo, ref tHi);
                    LimitBySide(edgeB, -1d, ax, ay, dx, dy, ref tLo, ref tHi);
                }
            }

            if (tLo > tHi + Eps) return NoFit(wLine, hLine);

            double x = mx + tLo * dx, y = my + tLo * dy;
            double dist = Math.Sqrt((x - mx) * (x - mx) + (y - my) * (y - my));
            return new RectFitResult2(true, x, y, dist, wLine, hLine);
        }

        /// <summary>
        /// Largest rectangle width that fits in the sector for the given height, using the same
        /// placement rule as <see cref="FindBestFit"/> (centre slides along the bisector).
        /// Returns 0 if not even a zero-width rectangle of that height fits.
        /// <paramref name="fit"/> is the placement at the returned width.
        /// NOTE: endDegrees is NOT the sweep. It is start + sweep.
        /// </summary>
        public static double FindMaxWidth(
            double radius,
            double startDegrees,
            double endDegrees,
            double textHeight,
            double cx,
            double cy,
            out RectFitResult2 fit)
        {
            double sweep = Math.Min(Math.Abs(endDegrees - startDegrees), 360d);
            double start = Normalize(Math.Min(startDegrees, endDegrees));

            var wLine = WidestLine(radius, start, sweep, 0d, cx, cy);
            var hLine = WidestLine(radius, Normalize(start - 90d), sweep, 90d, cx, cy);

            fit = NoFit(wLine, hLine);

            // Height alone already too large.
            if (textHeight > Length(hLine) + Eps) return 0d;

            // Upper bound: the widest horizontal line in the sector.
            double hi = Length(wLine);
            var r = FitAlongBisector(radius, start, sweep, hi, textHeight, cx, cy, wLine, hLine);
            if (r.Fits) { fit = r; return hi; }

            // Lower bound: a zero-width rectangle (a vertical segment) must fit, else nothing does.
            double lo = 0d;
            r = FitAlongBisector(radius, start, sweep, lo, textHeight, cx, cy, wLine, hLine);
            if (!r.Fits) return 0d;
            fit = r;

            // Fitting is monotonic in width (a narrower rect at the same centre is contained in the
            // wider one, and the allowed region is convex), so bisection is exact up to tolerance.
            double tol = Math.Max(radius, 1d) * 1e-6;
            for (int i = 0; i < 60 && hi - lo > tol; i++)
            {
                double mid = 0.5d * (lo + hi);
                r = FitAlongBisector(radius, start, sweep, mid, textHeight, cx, cy, wLine, hLine);
                if (r.Fits) { lo = mid; fit = r; }
                else hi = mid;
            }
            return lo;
        }

        ///// <summary>NOTE: endDegrees is NOT the sweep. It is start + sweep.</summary>
        //public static RectFitResult2 FindBestFit(
        //    double radius,
        //    double startDegrees,
        //    double endDegrees,
        //    double textWidth,
        //    double textHeight,
        //    double cx,
        //    double cy)
        //{
        //    double sweep = Math.Min(Math.Abs(endDegrees - startDegrees), 360d);
        //    double start = Normalize(Math.Min(startDegrees, endDegrees));

        //    var wLine = WidestLine(radius, start, sweep, 0d, cx, cy);
        //    var hLine = WidestLine(radius, Normalize(start - 90d), sweep, 90d, cx, cy);

        //    // Necessary condition: the rectangle's edges are lines inside the sector.
        //    if (textWidth > Length(wLine) + Eps || textHeight > Length(hLine) + Eps)
        //    {
        //        return new RectFitResult2(false, 0, 0, double.PositiveInfinity, wLine, hLine);
        //    }

        //    // Target: the arc midpoint. Slide the rectangle centre from there straight toward the circle
        //    // centre:  c(t) = M + t * (C - M),  t in [0, 1]  (linear interpolation).
        //    double midRad = ToRad(start + sweep * 0.5d);
        //    double mx = cx + radius * Math.Cos(midRad);
        //    double my = cy + radius * Math.Sin(midRad);
        //    double dx = cx - mx, dy = cy - my;

        //    // Angle check: which straight edges bound the label?
        //    //   sweep <= 180 : the two sector edges
        //    //   sweep  > 180 : the half-circle facing the midpoint (the sector always contains it)
        //    //   sweep >= 360 : none, only the circle
        //    double edgeA = start, edgeB = start + sweep;
        //    bool hasEdges = sweep < 360d - Eps;
        //    if (sweep > 180d)
        //    {
        //        double midDeg = start + sweep * 0.5d;
        //        edgeA = midDeg - 90d;
        //        edgeB = midDeg + 90d;
        //    }

        //    double tLo = 0d, tHi = 1d;
        //    for (int i = 0; i < 4; i++)
        //    {
        //        double ox = (i & 1) == 0 ? -textWidth * 0.5d : textWidth * 0.5d;
        //        double oy = (i & 2) == 0 ? -textHeight * 0.5d : textHeight * 0.5d;

        //        // Corner relative to the circle centre at t = 0; it moves by t * (dx, dy).
        //        double ax = mx + ox - cx, ay = my + oy - cy;

        //        // Circle: |A + tD|^2 <= r^2  ->  quadratic in t, keep the range between the roots.
        //        double qa = dx * dx + dy * dy;
        //        double qb = 2d * (ax * dx + ay * dy);
        //        double qc = ax * ax + ay * ay - radius * radius;
        //        double disc = qb * qb - 4d * qa * qc;
        //        if (disc < 0) return NoFit(wLine, hLine);
        //        double sq = Math.Sqrt(disc);
        //        tLo = Math.Max(tLo, (-qb - sq) / (2d * qa));
        //        tHi = Math.Min(tHi, (-qb + sq) / (2d * qa));

        //        // Edges: the corner must be on the inner side of each edge line. This is the kx + m
        //        // side test written as a cross product, so vertical edges need no special case.
        //        if (hasEdges)
        //        {
        //            LimitBySide(edgeA, +1d, ax, ay, dx, dy, ref tLo, ref tHi);
        //            LimitBySide(edgeB, -1d, ax, ay, dx, dy, ref tLo, ref tHi);
        //        }
        //    }

        //    if (tLo > tHi + Eps) return NoFit(wLine, hLine);

        //    // Smallest t = closest to the midpoint along this path.
        //    double x = mx + tLo * dx, y = my + tLo * dy;
        //    double dist = Math.Sqrt((x - mx) * (x - mx) + (y - my) * (y - my));
        //    return new RectFitResult2(true, x, y, dist, wLine, hLine);
        //}

        static RectFitResult2 NoFit(TestLine wLine, TestLine hLine) =>
            new RectFitResult2(false, 0, 0, double.PositiveInfinity, wLine, hLine);
        /// <summary>
        /// Largest rectangle height that fits in the sector for the given width, using the same
        /// placement rule as <see cref="FindBestFit"/> (centre slides along the bisector).
        /// Returns 0 if not even a zero-height rectangle of that width fits.
        /// <paramref name="fit"/> is the placement at the returned height.
        /// NOTE: endDegrees is NOT the sweep. It is start + sweep.
        /// </summary>
        public static double FindMaxHeight(
            double radius,
            double startDegrees,
            double endDegrees,
            double textWidth,
            double cx,
            double cy,
            out RectFitResult2 fit)
        {
            double sweep = Math.Min(Math.Abs(endDegrees - startDegrees), 360d);
            double start = Normalize(Math.Min(startDegrees, endDegrees));

            var wLine = WidestLine(radius, start, sweep, 0d, cx, cy);
            var hLine = WidestLine(radius, Normalize(start - 90d), sweep, 90d, cx, cy);

            fit = NoFit(wLine, hLine);

            // Width alone already too large.
            if (textWidth > Length(wLine) + Eps) return 0d;

            // Upper bound: the tallest vertical line in the sector.
            double hi = Length(hLine);
            var r = FitAlongBisector(radius, start, sweep, textWidth, hi, cx, cy, wLine, hLine);
            if (r.Fits) { fit = r; return hi; }

            // Lower bound: a zero-height rectangle (a horizontal segment) must fit, else nothing does.
            double lo = 0d;
            r = FitAlongBisector(radius, start, sweep, textWidth, lo, cx, cy, wLine, hLine);
            if (!r.Fits) return 0d;
            fit = r;

            // Monotonic in height (a shorter rect at the same centre is contained in the taller one).
            double tol = Math.Max(radius, 1d) * 1e-6;
            for (int i = 0; i < 60 && hi - lo > tol; i++)
            {
                double mid = 0.5d * (lo + hi);
                r = FitAlongBisector(radius, start, sweep, textWidth, mid, cx, cy, wLine, hLine);
                if (r.Fits) { lo = mid; fit = r; }
                else hi = mid;
            }
            return lo;
        }
        /// <summary>
        /// Restricts t so that the point A + t*D stays on the inner side of the edge at edgeDeg.
        /// side = +1 for the start edge (inside is counter-clockwise of it), -1 for the end edge.
        /// side * cross(edgeDir, A + tD) >= 0  is linear in t:  f0 + t*f1 >= 0.
        /// </summary>
        static void LimitBySide(double edgeDeg, double side, double ax, double ay, double dx, double dy,
                                ref double tLo, ref double tHi)
        {
            double ux = Math.Cos(ToRad(edgeDeg)), uy = Math.Sin(ToRad(edgeDeg));
            double f0 = side * (ux * ay - uy * ax);
            double f1 = side * (ux * dy - uy * dx);

            if (Math.Abs(f1) < 1e-12)
            {
                if (f0 < -Eps) { tLo = 1d; tHi = 0d; }   // moving parallel to the edge on the wrong side
            }
            else if (f1 > 0) tLo = Math.Max(tLo, -f0 / f1);
            else tHi = Math.Min(tHi, -f0 / f1);
        }

        #region Widest / tallest line

        /// <summary>
        /// Widest line parallel to the x-axis of a frame rotated by frameDegrees.
        /// (start is already expressed in that frame.)
        /// </summary>
        static TestLine WidestLine(double r, double start, double sweep, double frameDegrees, double cx, double cy)
        {
            double bestLen = -1;
            var best = new TestLine(new Vector2(cx, cy), new Vector2(cx, cy));

            // Upper half (h = 0) and lower half (h = 180). k = -1 catches the part of a sector that wraps past 360.
            for (int h = 0; h <= 180; h += 180)
            {
                for (int k = 0; k >= -1; k--)
                {
                    double lo = Math.Max(start + 360d * k, h);
                    double hi = Math.Min(start + sweep + 360d * k, h + 180d);
                    if (hi - lo <= Eps) continue;

                    double len = ChordInUpperHalf(lo - h, hi - h, r, out double xl, out double xr, out double d);
                    if (len > bestLen)
                    {
                        bestLen = len;
                        double rot = h + frameDegrees;
                        best = new TestLine(Rotate(xl, d, rot, cx, cy), Rotate(xr, d, rot, cx, cy));
                    }
                }
            }
            return best;
        }

        /// <summary>
        /// Widest horizontal chord for the angle interval [a, b] in the upper half-plane (degrees, 0..180).
        /// Returns the length; xl/xr are the end x-offsets from the centre, d the y-offset.
        /// </summary>
        static double ChordInUpperHalf(double a, double b, double r, out double xl, out double xr, out double d)
        {
            double alpha = a, beta = 180d - b;
            double p = Math.Min(alpha, beta);
            double q = Math.Max(alpha, beta);

            double phi = Math.Min(Math.Max(90d - q, p), q);
            double phiRad = ToRad(phi);
            d = r * Math.Sin(phiRad);

            xr = phi >= a - Eps ? r * Math.Cos(phiRad) : d / Math.Tan(ToRad(a));
            xl = 180d - phi <= b + Eps ? -r * Math.Cos(phiRad) : d / Math.Tan(ToRad(b));

            return xr - xl;
        }

        #endregion

        #region Helpers

        static double Length(TestLine l)
        {
            double dx = l.End.X - l.Start.X, dy = l.End.Y - l.Start.Y;
            return Math.Sqrt(dx * dx + dy * dy);
        }

        static Vector2 Rotate(double x, double y, double degrees, double cx, double cy)
        {
            double t = ToRad(degrees), c = Math.Cos(t), s = Math.Sin(t);
            return new Vector2(cx + x * c - y * s, cy + x * s + y * c);
        }

        static double Clamp(double v, double lo, double hi) => v < lo ? lo : (v > hi ? hi : v);

        static double Normalize(double deg)
        {
            deg %= 360d;
            return deg < 0 ? deg + 360d : deg;
        }

        static double ToRad(double deg) => deg * Math.PI / 180d;

        #endregion
    }
}
