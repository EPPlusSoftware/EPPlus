using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTextContainer
{
    /// <summary>
    /// A 2D affine transform as in SVG: x' = a x + c y + e, y' = b x + d y + f.
    /// Shared by the tests that read where the SVG draws things.
    /// </summary>
    internal sealed class SvgAffine
    {
        public double A, B, C, D, E, F;

        public static SvgAffine Identity => new SvgAffine { A = 1, D = 1 };

        public static SvgAffine Translate(double x, double y) => new SvgAffine { A = 1, D = 1, E = x, F = y };

        public static SvgAffine Scale(double x, double y) => new SvgAffine { A = x, D = y };

        public static SvgAffine Rotate(double degrees)
        {
            var r = degrees * Math.PI / 180d;
            return new SvgAffine { A = Math.Cos(r), B = Math.Sin(r), C = -Math.Sin(r), D = Math.Cos(r) };
        }

        /// <summary>
        /// This transform followed, on the inside, by <paramref name="inner"/>: the parent's matrix then the child's.
        /// </summary>
        public SvgAffine Then(SvgAffine inner) => new SvgAffine
        {
            A = A * inner.A + C * inner.B,
            B = B * inner.A + D * inner.B,
            C = A * inner.C + C * inner.D,
            D = B * inner.C + D * inner.D,
            E = A * inner.E + C * inner.F + E,
            F = B * inner.E + D * inner.F + F
        };

        public (double X, double Y) Apply(double x, double y) => (A * x + C * y + E, B * x + D * y + F);

        /// <summary>
        /// Applies only the rotation, scale and skew: for vectors such as an ellipse's axes.
        /// </summary>
        public (double X, double Y) ApplyLinear(double x, double y) => (A * x + C * y, B * x + D * y);

        /// <summary>
        /// The average scale: how much a length (such as a stroke width or a font size) grows.
        /// </summary>
        public double LengthScale => Math.Sqrt(Math.Abs(A * D - B * C));

        /// <summary>
        /// The angle the x axis is turned by, in degrees.
        /// </summary>
        public double AngleDegrees => Math.Atan2(B, A) * 180d / Math.PI;

        static readonly Regex Function = new Regex(@"(translate|rotate|scale|skewX|skewY|matrix)\s*\(([^)]*)\)", RegexOptions.Compiled);

        /// <summary>
        /// Parses an SVG transform attribute. A missing or empty attribute is the identity.
        /// </summary>
        public static SvgAffine Parse(string transform)
        {
            var result = Identity;
            if (string.IsNullOrEmpty(transform))
            {
                return result;
            }
            foreach (Match m in Function.Matches(transform))
            {
                var v = SvgGeometry.Numbers(m.Groups[2].Value);
                SvgAffine t;
                switch (m.Groups[1].Value)
                {
                    case "translate":
                        t = Translate(v[0], v.Count > 1 ? v[1] : 0);
                        break;
                    case "scale":
                        t = Scale(v[0], v.Count > 1 ? v[1] : v[0]);
                        break;
                    case "rotate":
                        t = Rotate(v[0]);
                        if (v.Count >= 3)
                        {
                            t = Translate(v[1], v[2]).Then(t).Then(Translate(-v[1], -v[2]));
                        }
                        break;
                    case "skewX":
                        t = new SvgAffine { A = 1, C = Math.Tan(v[0] * Math.PI / 180d), D = 1 };
                        break;
                    case "skewY":
                        t = new SvgAffine { A = 1, B = Math.Tan(v[0] * Math.PI / 180d), D = 1 };
                        break;
                    default:
                        t = new SvgAffine { A = v[0], B = v[1], C = v[2], D = v[3], E = v[4], F = v[5] };
                        break;
                }
                result = result.Then(t);
            }
            return result;
        }
    }

    /// <summary>
    /// Reading numbers and transforms from SVG elements.
    /// </summary>
    internal static class SvgGeometry
    {
        internal static readonly Regex NumberPattern = new Regex(@"-?\d*\.?\d+(?:[eE][-+]?\d+)?", RegexOptions.Compiled);

        /// <summary>
        /// The first number in the value (units such as px are ignored), or 0 if there is none.
        /// </summary>
        public static double Number(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return 0d;
            }
            var m = NumberPattern.Match(value);
            return m.Success ? double.Parse(m.Value, CultureInfo.InvariantCulture) : 0d;
        }

        /// <summary>
        /// All numbers in the value, in order.
        /// </summary>
        public static List<double> Numbers(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return new List<double>();
            }
            return NumberPattern.Matches(value).Cast<Match>().Select(m => double.Parse(m.Value, CultureInfo.InvariantCulture)).ToList();
        }

        /// <summary>
        /// The transform of an element: its transform attribute, applied around its transform-origin.
        /// </summary>
        public static SvgAffine LocalTransform(XElement element)
        {
            var transform = SvgAffine.Parse(element.Attribute("transform")?.Value);
            var origin = element.Attribute("transform-origin")?.Value;
            if (string.IsNullOrEmpty(origin) == false)
            {
                var o = Numbers(origin);
                var ox = o.Count > 0 ? o[0] : 0d;
                var oy = o.Count > 1 ? o[1] : 0d;
                transform = SvgAffine.Translate(ox, oy).Then(transform).Then(SvgAffine.Translate(-ox, -oy));
            }
            return transform;
        }
    }
}
