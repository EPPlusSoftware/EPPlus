/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  23/11/2026         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.Fonts.OpenType.Utils;
using System.Globalization;
using System.Text;

namespace EPPlus.DrawingRenderer.Svg
{
    public class SvgRectRenderer : SvgBaseRenderer<RectRenderItem>
    {
        public SvgRectRenderer(StringBuilder outputStream) : base(outputStream)
        {

        }
        internal string Suffix = "px";
        public override void Render(RectRenderItem item)
        {
            var shadow = item.Style?.OuterShadowEffect;
            if (Suffix != "%" && shadow != null && shadow.HasTransform && string.IsNullOrEmpty(shadow.BlurFilterName) == false)
            {
                RenderTransformedShadow(item, shadow);
            }
            if (Suffix == "%")
            {
                OutputStream.AppendFormat("<rect x=\"{0}\" y=\"{1}\" width=\"{2}\" height=\"{3}\" ",
                item.Left.ToString(CultureInfo.InvariantCulture) + Suffix,
                item.Top.ToString(CultureInfo.InvariantCulture) + Suffix,
                item.Width.ToString(CultureInfo.InvariantCulture) + Suffix,
                item.Height.ToString(CultureInfo.InvariantCulture) + Suffix);
            }
            else
            {
                OutputStream.AppendFormat("<rect x=\"{0}\" y=\"{1}\" width=\"{2}\" height=\"{3}\" ",
                item.Left.PointToPixelString(),
                item.Top.PointToPixelString(),
                item.Width.PointToPixelString(),
                item.Height.PointToPixelString());
            }
            if(item.RoundedCornerRadius>0)
            { 
                OutputStream.AppendFormat("rx=\"{0}\" ry=\"{1}\" ", item.RoundedCornerRadius.PointToPixelString(), item.RoundedCornerRadius.PointToPixelString());
            }
            RenderBase(item);
            OutputStream.AppendFormat("/>");
        }

        /// <summary>
        /// Draws a scaled or skewed shadow (a perspective shadow in Excel) as a blurred copy of the rectangle, before the rectangle itself.
        /// The shape is scaled and skewed around the alignment point and then moved by the shadow distance.
        /// The blur is applied by a group outside the transform, so it is not scaled with the shape.
        /// </summary>
        private void RenderTransformedShadow(RectRenderItem item, RenderShadowEffect shadow)
        {
            item.Style.GetOuterShadowColor(out string color, out double opacity);
            var ax = item.Left + item.Width * shadow.AlignX;
            var ay = item.Top + item.Height * shadow.AlignY;
            var angle = (shadow.Direction ?? 0D) * Math.PI / 180D;
            var dx = shadow.Distance * Math.Cos(angle);
            var dy = shadow.Distance * Math.Sin(angle);
            var ci = CultureInfo.InvariantCulture;
            var transform = $"translate({(ax + dx).PointToPixelString()} {(ay + dy).PointToPixelString()}) " +
                            $"scale({shadow.ScaleX.ToString(ci)} {shadow.ScaleY.ToString(ci)}) " +
                            $"skewX({shadow.SkewX.ToString(ci)}) skewY({shadow.SkewY.ToString(ci)}) " +
                            $"translate({(-ax).PointToPixelString()} {(-ay).PointToPixelString()})";
            OutputStream.Append($"<g filter=\"url(#{shadow.BlurFilterName})\">");
            OutputStream.AppendFormat("<rect x=\"{0}\" y=\"{1}\" width=\"{2}\" height=\"{3}\" ",
                item.Left.PointToPixelString(),
                item.Top.PointToPixelString(),
                item.Width.PointToPixelString(),
                item.Height.PointToPixelString());
            if (item.RoundedCornerRadius > 0)
            {
                OutputStream.AppendFormat("rx=\"{0}\" ry=\"{1}\" ", item.RoundedCornerRadius.PointToPixelString(), item.RoundedCornerRadius.PointToPixelString());
            }
            OutputStream.Append($"fill=\"{color}\" fill-opacity=\"{opacity.ToString("0.##", ci)}\" transform=\"{transform}\"/></g>");
        }
    }
    public class SvgUseReferenceRenderer : SvgBaseRenderer<UseReferenceRenderItem>
    {
        public SvgUseReferenceRenderer(StringBuilder outputStream) : base(outputStream)
        {
        }
        internal string Suffix = "px";
        public override void Render(UseReferenceRenderItem item)
        {
            string renderStr = $"<use x=\"{item.X.PointToPixelString()}\" y=\"{item.Y.PointToPixelString()}\" href=\"{item.Href}\"/>";
            OutputStream.Append(renderStr);
        }
    }
}
