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
namespace EPPlus.DrawingRenderer.Svg
{
    /// <summary>
    /// How far the content of an svg reaches outside the drawing on each side, in points.
    /// The svg is this much larger than the drawing when <see cref="SvgRenderOptions.ExpandToContent"/> is set.
    /// </summary>
    public class SvgOverflow
    {
        /// <summary>
        /// The overflow to the left of the drawing, in points.
        /// </summary>
        public double Left { get; internal set; }
        /// <summary>
        /// The overflow above the drawing, in points.
        /// </summary>
        public double Top { get; internal set; }
        /// <summary>
        /// The overflow to the right of the drawing, in points.
        /// </summary>
        public double Right { get; internal set; }
        /// <summary>
        /// The overflow below the drawing, in points.
        /// </summary>
        public double Bottom { get; internal set; }
        /// <summary>
        /// True if the content is within the drawing.
        /// </summary>
        public bool IsEmpty => Left == 0D && Top == 0D && Right == 0D && Bottom == 0D;
    }
}
