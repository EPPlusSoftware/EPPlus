/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  07/12/2026         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using System;
using System.Collections.Generic;

namespace EPPlus.DrawingRenderer.RenderItems
{
    /// <summary>
    /// The four sloped edges a top bevel adds to a rectangle, seen from the front.
    /// </summary>
    internal enum BevelFacet
    {
        Top,
        Bottom,
        Left,
        Right
    }

    /// <summary>
    /// A gradient stop of the shading overlay for a bevel facet.
    /// The overlay is white (lighten) or black (darken) with an opacity, so it works on top of any fill.
    /// A black overlay with opacity a gives fill * (1 - a), i.e. multiplicative shading.
    /// </summary>
    internal struct BevelShadingStop
    {
        internal BevelShadingStop(double offset, bool lighten, double opacity)
        {
            Offset = offset;
            Lighten = lighten;
            Opacity = opacity;
        }
        /// <summary>
        /// 0 is the outer edge of the facet, 1 is the inner edge where it meets the flat face.
        /// </summary>
        internal double Offset { get; }
        internal bool Lighten { get; }
        internal double Opacity { get; }
    }

    /// <summary>
    /// Approximates how Excel shades a top bevel with an orthographic front camera.
    /// Each facet is a surface that rises from the outer edge of the shape towards the face, following the profile of the bevel preset.
    /// The surface normal is lit by a directional light and compared with the flat face, which keeps the fill color.
    /// </summary>
    internal static class BevelShading
    {
        //Light direction (x right, y down, z towards the viewer).
        //Approximates the default three point light rig from the top. Tuned against Excel's rendering of the legacy chart styles 26 and 42.
        static readonly double _lx, _ly, _lz;
        //Gain of the highlight on the top and bottom facets. The side facets are only darkened, as in Excel.
        const double HighlightGain = 0.75;
        //The fill lights of the rig. Keeps facets turned away from the key light from going black.
        const double Ambient = 0.25;
        const int Samples = 8;
        const double MaxSlopeRatio = 20;

        static BevelShading()
        {
            double x = -0.2, y = -0.65, z = 0.73;
            var l = Math.Sqrt(x * x + y * y + z * z);
            _lx = x / l;
            _ly = y / l;
            _lz = z / l;
        }

        /// <summary>
        /// How far the bevel reaches in from the edge of a shape of the supplied size.
        /// The bevel can never be wider than half the shape, so narrow shapes gets a rounded ridge.
        /// </summary>
        internal static double GetInset(RenderBevelEffect bevel, double width, double height)
        {
            var max = Math.Min(Math.Abs(width), Math.Abs(height)) / 2;
            return Math.Max(0, Math.Min(bevel.Width, max));
        }

        /// <summary>
        /// The bevel height divided by its (possibly clamped) inset. Rounded so shapes of similar size can share gradients.
        /// </summary>
        internal static double GetSlopeRatio(RenderBevelEffect bevel, double inset)
        {
            if (inset <= 0) return 0;
            var ratio = Math.Min(MaxSlopeRatio, bevel.Height / inset);
            return Math.Round(ratio * 20) / 20;
        }

        internal static List<BevelShadingStop> GetStops(RenderBevelType type, BevelFacet facet, double slopeRatio)
        {
            GetOutwardDirection(facet, out double dx, out double dy);
            var samples = GetSampleCount(type);
            var ret = new List<BevelShadingStop>();
            for (int i = 0; i <= samples; i++)
            {
                var offset = (double)i / samples;
                //Avoid the vertical tangent at the very edge of e.g. the circle profile.
                var u = Math.Max(0.02, Math.Min(0.995, offset));
                var s = slopeRatio * GetProfileSlope(type, u);

                //A facet rising inwards (s > 0) has its normal leaning outwards. An inset (s < 0) leans inwards.
                double nx = dx * s, ny = dy * s, nz = 1;
                var nl = Math.Sqrt(nx * nx + ny * ny + nz * nz);
                var diffuse = Math.Max(0, (nx * _lx + ny * _ly + nz * _lz) / nl);
                var brightness = Ambient + (1 - Ambient) * diffuse;
                var flat = Ambient + (1 - Ambient) * _lz;     //The flat face keeps the fill color.

                if (brightness >= flat)
                {
                    var opacity = dy == 0 ? 0 : Math.Min(1, HighlightGain * (brightness - flat) / (1 - flat));
                    ret.Add(new BevelShadingStop(offset, true, opacity));
                }
                else
                {
                    ret.Add(new BevelShadingStop(offset, false, 1 - brightness / flat));
                }
            }
            return ret;
        }

        /// <summary>
        /// The gradient vector for the facet in object bounding box units, from the outer edge to the inner edge.
        /// </summary>
        internal static void GetGradientVector(BevelFacet facet, out int x1, out int y1, out int x2, out int y2)
        {
            switch (facet)
            {
                case BevelFacet.Top:
                    x1 = 0; y1 = 0; x2 = 0; y2 = 1;
                    break;
                case BevelFacet.Bottom:
                    x1 = 0; y1 = 1; x2 = 0; y2 = 0;
                    break;
                case BevelFacet.Left:
                    x1 = 0; y1 = 0; x2 = 1; y2 = 0;
                    break;
                default:
                    x1 = 1; y1 = 0; x2 = 0; y2 = 0;
                    break;
            }
        }

        private static void GetOutwardDirection(BevelFacet facet, out double dx, out double dy)
        {
            switch (facet)
            {
                case BevelFacet.Top:
                    dx = 0; dy = -1;
                    break;
                case BevelFacet.Bottom:
                    dx = 0; dy = 1;
                    break;
                case BevelFacet.Left:
                    dx = -1; dy = 0;
                    break;
                default:
                    dx = 1; dy = 0;
                    break;
            }
        }

        /// <summary>
        /// Profiles with ridges or steps need more gradient stops to keep their shape.
        /// </summary>
        private static int GetSampleCount(RenderBevelType type)
        {
            switch (type)
            {
                case RenderBevelType.ArtDeco:
                case RenderBevelType.Cross:
                case RenderBevelType.Divot:
                case RenderBevelType.Riblet:
                    return 24;
                default:
                    return 8;
            }
        }

        /// <summary>
        /// The slope dz/du of the bevel profile, where u goes from 0 at the outer edge to 1 at the inner edge.
        /// </summary>
        private static double GetProfileSlope(RenderBevelType type, double u)
        {
            switch (type)
            {
                case RenderBevelType.Angle:
                    return 1;
                case RenderBevelType.Circle:
                    var v = 1 - u;
                    return v / Math.Sqrt(Math.Max(1e-6, 1 - v * v));
                default:
                    const double e = 0.002;
                    return (GetProfileHeight(type, Math.Min(1, u + e)) - GetProfileHeight(type, Math.Max(0, u - e))) / (Math.Min(1, u + e) - Math.Max(0, u - e));
            }
        }

        /// <summary>
        /// The height z of the bevel profile, normally from 0 at the outer edge to 1 where it meets the face.
        /// The profiles approximates Office's presets. Only the slope is used, so the face does not have to be at z = 1.
        /// </summary>
        private static double GetProfileHeight(RenderBevelType type, double u)
        {
            switch (type)
            {
                case RenderBevelType.Angle:
                    return u;                                       //Straight 45 degree (with w = h) frame.
                case RenderBevelType.Convex:
                    return 1 - (1 - u) * (1 - u);                   //Rounded over the full width, softer edge than circle.
                case RenderBevelType.SoftRound:
                    return SmoothStep(u);                           //Flat at the edge and at the face, rounded in between.
                case RenderBevelType.Slope:
                    return 1 - Math.Pow(1 - u, 1.5);                //A wide, gently rounded slope.
                case RenderBevelType.CoolSlant:
                    return u * u;                                   //Flat at the edge, steepest where it meets the face.
                case RenderBevelType.HardEdge:
                    return 1 - Math.Pow(1 - u, 6);                  //A steep, narrow edge and then flat.
                case RenderBevelType.RelaxedInset:
                    return (1 - u) * (1 - u);                       //Raised rim, the face is pressed in.
                case RenderBevelType.Cross:
                    return Math.Sin(Math.PI * u);                   //A ridge in the middle of the bevel.
                case RenderBevelType.Divot:
                    return SmoothStep(u / 0.3) - 0.6 * Bump((u - 0.35) / 0.5); //A rim followed by a groove.
                case RenderBevelType.Riblet:
                    return 0.5 * u + 0.5 * Bump(3 * u - Math.Floor(3 * u)); //Three thin ribs.
                case RenderBevelType.ArtDeco:
                    var step = Math.Min(2, Math.Floor(3 * u));       //Three steps.
                    return (step + SmoothStep((3 * u - step) / 0.4)) / 3;
                case RenderBevelType.Circle:
                default:
                    var v = 1 - u;
                    return Math.Sqrt(Math.Max(0, 1 - v * v));
            }
        }

        private static double SmoothStep(double t)
        {
            t = Math.Max(0, Math.Min(1, t));
            return t * t * (3 - 2 * t);
        }

        private static double Bump(double t)
        {
            if (t <= 0 || t >= 1) return 0;
            return Math.Sin(Math.PI * t);
        }
    }
}
