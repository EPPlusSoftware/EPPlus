/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  08/12/2026         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using System;

namespace EPPlus.DrawingRenderer.RenderItems
{
    /// <summary>
    /// A directional light of a bevel light rig.
    /// </summary>
    internal class BevelLight
    {
        /// <param name="azimuth">Direction towards the light in the plane of the drawing, in degrees clockwise from the positive x axis (y down).</param>
        /// <param name="elevation">Angle above the plane of the drawing, in degrees. 90 is straight towards the viewer.</param>
        /// <param name="weight">The intensity of the light.</param>
        internal BevelLight(double azimuth, double elevation, double weight)
        {
            var az = azimuth * Math.PI / 180;
            var el = elevation * Math.PI / 180;
            X = Math.Cos(el) * Math.Cos(az);
            Y = Math.Cos(el) * Math.Sin(az);
            Z = Math.Sin(el);
            Weight = weight;
        }
        /// <summary>
        /// Unit vector towards the light, x right, y down, z towards the viewer.
        /// </summary>
        internal double X { get; }
        internal double Y { get; }
        internal double Z { get; }
        internal double Weight { get; }
    }

    /// <summary>
    /// The lights used to shade a bevel. 
    /// The brightness of a surface with normal n is Ambient + (1 - Ambient) * sum(Weight * max(0, n . L)), relative to the flat face which keeps the fill color.
    /// Brightness above the flat face adds white, scaled by HighlightGain.
    /// </summary>
    internal class BevelLightRig
    {
        internal BevelLightRig(double ambient, double highlightGain, params BevelLight[] lights)
        {
            Ambient = ambient;
            HighlightGain = highlightGain;
            Lights = lights;
        }
        internal double Ambient { get; }
        internal double HighlightGain { get; }
        internal BevelLight[] Lights { get; }

        /// <summary>
        /// The brightness of the flat face.
        /// </summary>
        internal double FlatBrightness
        {
            get
            {
                var sum = 0D;
                foreach (var l in Lights) sum += l.Weight * l.Z;
                return Ambient + (1 - Ambient) * sum;
            }
        }

        /// <summary>
        /// Excel's "threePt" light rig with the default material, as seen with an orthographic front camera.
        /// Fitted against Excel's rendering of legacy chart style 26 (circle top bevel 5pt x 2pt).
        /// A grazing light from the top gives the bright band on upper edges, a light from below left keeps lower edges neutral.
        /// </summary>
        internal static BevelLightRig ThreePoint { get; } = new BevelLightRig(0, 0.213,
            new BevelLight(112.76, 63.20, 0.872),
            new BevelLight(278.08, 12.19, 0.808));
    }

    /// <summary>
    /// The profiles of the bevel presets. 
    /// The height z goes from 0 at the outer edge (u = 0) to 1 where the bevel meets the face (u = 1).
    /// Circle is verified against Excel. The other profiles approximates Office's presets and need to be verified.
    /// </summary>
    internal static class BevelProfile
    {
        internal static double GetHeight(RenderBevelType type, double u)
        {
            u = Math.Max(0, Math.Min(1, u));
            switch (type)
            {
                case RenderBevelType.Angle:
                    return u;                                       //Straight slope.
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

        /// <summary>
        /// The slope dz/du of the profile.
        /// </summary>
        internal static double GetSlope(RenderBevelType type, double u)
        {
            const double e = 1e-3;
            double u0 = Math.Max(0, u - e), u1 = Math.Min(1, u + e);
            if (u1 <= u0) return 0;
            return (GetHeight(type, u1) - GetHeight(type, u0)) / (u1 - u0);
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