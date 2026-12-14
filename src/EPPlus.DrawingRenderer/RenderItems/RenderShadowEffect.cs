/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  27/11/2025         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using System.Drawing;

namespace EPPlus.DrawingRenderer.RenderItems
{
    public class RenderShadowEffect : RenderStyle
    {
        public Color OuterShadowEffectColor { get; set; }
        public double Distance { get; set; }
        public double? BlurRadius { get; set; }
        public double? Direction { get; set; }
        /// <summary>
        /// Horizontal scale of the shadow. 1 is the width of the shape.
        /// </summary>
        public double ScaleX { get; set; } = 1D;
        /// <summary>
        /// Vertical scale of the shadow. 1 is the height of the shape.
        /// </summary>
        public double ScaleY { get; set; } = 1D;
        /// <summary>
        /// Horizontal skew angle of the shadow, in degrees.
        /// </summary>
        public double SkewX { get; set; } = 0D;
        /// <summary>
        /// Vertical skew angle of the shadow, in degrees.
        /// </summary>
        public double SkewY { get; set; } = 0D;
        /// <summary>
        /// The point the shadow is scaled and skewed around, as a fraction of the shape width. 0 is the left edge.
        /// </summary>
        public double AlignX { get; set; } = 0.5D;
        /// <summary>
        /// The point the shadow is scaled and skewed around, as a fraction of the shape height. 0 is the top edge, 1 the bottom edge (the default alignment).
        /// </summary>
        public double AlignY { get; set; } = 1D;
        /// <summary>
        /// If the shadow is scaled or skewed, like the perspective shadows in Excel. Such a shadow can not be drawn with a drop shadow filter.
        /// </summary>
        public bool HasTransform => ScaleX != 1D || ScaleY != 1D || SkewX != 0D || SkewY != 0D;
        /// <summary>
        /// The id of the blur filter used when the shadow is drawn as a separate, transformed shape. Set when the defs are written.
        /// </summary>
        public string BlurFilterName { get; set; }

        public override string GetKey()
        {
            return $"{OuterShadowEffectColor.ToArgb()} {Distance} {BlurRadius} {Direction} {ScaleX} {ScaleY} {SkewX} {SkewY} {AlignX} {AlignY}";
        }
    }
}