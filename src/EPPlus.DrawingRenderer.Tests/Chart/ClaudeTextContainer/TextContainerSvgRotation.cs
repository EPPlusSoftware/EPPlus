using System.Globalization;
using System.Text.RegularExpressions;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTextContainer
{
    /// <summary>
    /// Reads how a text container's InnerRotation is written to the SVG.
    /// A Transform turns around its own origin, so the rotation point is a group placed at the pivot:
    /// &lt;g data-name="Rotation" transform="translate(cx, cy) rotate(a)"&gt;&lt;g data-name="RotationOffset" transform="translate(-cx, -cy)"&gt;
    /// </summary>
    internal static class TextContainerSvgRotation
    {
        const string Number = @"(-?\d+(?:\.\d+)?)";

        static readonly Regex RotationGroup = new Regex(
            @"data-name=""Rotation""\s+transform=""translate\(" + Number + @", " + Number + @"\)\s*(?:rotate\(" + Number + @"\))?",
            RegexOptions.Compiled);

        static readonly Regex OffsetGroup = new Regex(
            @"data-name=""RotationOffset""\s+transform=""translate\(" + Number + @", " + Number + @"\)",
            RegexOptions.Compiled);

        internal sealed class Rotation
        {
            /// <summary>The rotation point, relative to where the box starts.</summary>
            public double PivotX;
            public double PivotY;
            /// <summary>The angle, or 0 when the group is not rotated.</summary>
            public double Angle;
            /// <summary>The translation of the RotationOffset group inside the Rotation group.</summary>
            public double OffsetX;
            public double OffsetY;
        }

        /// <summary>
        /// Every text container rotation in the SVG, in document order.
        /// </summary>
        internal static List<Rotation> GetAll(string svg)
        {
            var result = new List<Rotation>();
            var rotations = RotationGroup.Matches(svg);
            var offsets = OffsetGroup.Matches(svg);
            Assert.AreEqual(rotations.Count, offsets.Count, "Every Rotation group must have a RotationOffset group. SVG: " + svg);
            for (int i = 0; i < rotations.Count; i++)
            {
                var r = rotations[i];
                var o = offsets[i];
                Assert.IsTrue(o.Index > r.Index, "The RotationOffset group must be inside its Rotation group. SVG: " + svg);
                result.Add(new Rotation
                {
                    PivotX = Parse(r.Groups[1].Value),
                    PivotY = Parse(r.Groups[2].Value),
                    Angle = r.Groups[3].Success ? Parse(r.Groups[3].Value) : 0d,
                    OffsetX = Parse(o.Groups[1].Value),
                    OffsetY = Parse(o.Groups[2].Value)
                });
            }
            return result;
        }

        /// <summary>
        /// The single text container rotation in the SVG.
        /// </summary>
        internal static Rotation GetSingle(string svg)
        {
            var all = GetAll(svg);
            Assert.AreEqual(1, all.Count, "Expected one text container. SVG: " + svg);
            return all[0];
        }

        /// <summary>
        /// The model is in points, the SVG in pixels (96 per inch).
        /// </summary>
        internal static double ToPixels(double points)
        {
            return points * 96d / 72d;
        }

        static double Parse(string value)
        {
            return double.Parse(value, CultureInfo.InvariantCulture);
        }
    }
}
