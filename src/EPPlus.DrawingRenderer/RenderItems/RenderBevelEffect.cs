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
using System.Globalization;

namespace EPPlus.DrawingRenderer.RenderItems
{
    /// <summary>
    /// The preset profile of a bevel. Mirrors the DrawingML ST_BevelPresetType.
    /// </summary>
    public enum RenderBevelType
    {
        Angle, ArtDeco, Circle, Convex, CoolSlant, Cross, Divot, HardEdge, RelaxedInset, Riblet, Slope, SoftRound
    }

    /// <summary>
    /// The preset light rig of a 3D scene. Mirrors the DrawingML ST_LightRigType.
    /// </summary>
    public enum RenderLightRigType
    {
        Balanced, BrightRoom, Chilly, Contrasting, Flat, Flood, Freezing, Glow, Harsh,
        LegacyFlat1, LegacyFlat2, LegacyFlat3, LegacyFlat4,
        LegacyHarsh1, LegacyHarsh2, LegacyHarsh3, LegacyHarsh4,
        LegacyNormal1, LegacyNormal2, LegacyNormal3, LegacyNormal4,
        Morning, Soft, Sunrise, Sunset, ThreePt, TwoPt
    }

    /// <summary>
    /// The direction of a light rig. Mirrors the DrawingML ST_LightRigDirection.
    /// </summary>
    public enum RenderLightDirection
    {
        Top, TopRight, Right, BottomRight, Bottom, BottomLeft, Left, TopLeft
    }

    /// <summary>
    /// The preset material of a 3D shape. Mirrors the DrawingML ST_PresetMaterialType.
    /// </summary>
    public enum RenderMaterialType
    {
        Clear, DkEdge, Flat, LegacyMatte, LegacyMetal, LegacyPlastic, LegacyWireframe, Matte, Metal, Plastic, Powder, SoftEdge, Softmetal, TranslucentPowder, WarmMatte
    }

    /// <summary>
    /// A bevel on the top face of the shape, rendered as an svg filter for any shape.
    /// </summary>
    public class RenderBevelEffect : RenderStyle
    {
        /// <summary>
        /// The width of the bevel in points, i.e. how far it reaches in from the edge of the shape.
        /// </summary>
        public double Width { get; set; } = 6;
        /// <summary>
        /// The height of the bevel in points, i.e. how far it rises out of the face of the shape.
        /// </summary>
        public double Height { get; set; } = 6;
        /// <summary>
        /// The profile of the bevel.
        /// </summary>
        public RenderBevelType BevelType { get; set; } = RenderBevelType.Circle;
        /// <summary>
        /// The light rig of the scene.
        /// </summary>
        public RenderLightRigType LightRig { get; set; } = RenderLightRigType.ThreePt;
        /// <summary>
        /// The direction of the light rig.
        /// </summary>
        public RenderLightDirection LightDirection { get; set; } = RenderLightDirection.Top;
        /// <summary>
        /// Additional clockwise rotation of the light rig in degrees, the revolution of the light rig's rotation (lightRig/rot/@rev).
        /// </summary>
        public double LightRotation { get; set; }
        /// <summary>
        /// The material of the shape.
        /// </summary>
        public RenderMaterialType Material { get; set; } = RenderMaterialType.WarmMatte;

        public override string GetKey()
        {
            return $"Bevel {BevelType} {Width.ToString(CultureInfo.InvariantCulture)} {Height.ToString(CultureInfo.InvariantCulture)} {LightRig} {LightDirection} {LightRotation.ToString(CultureInfo.InvariantCulture)} {Material}";
        }

        internal RenderBevelEffect Clone()
        {
            return new RenderBevelEffect { Width = Width, Height = Height, BevelType = BevelType, LightRig = LightRig, LightDirection = LightDirection, LightRotation = LightRotation, Material = Material };
        }
    }
}