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
            if (Suffix == "px")
            {
                RenderTopBevel(item);
            }
        }

        /// <summary>
        /// Renders the top bevel as four facets on top of the rectangle, each shaded by a white or black gradient.
        /// The facets are mitered at the corners. If the bevel is wider than half the rectangle the inner edges meet in a ridge.
        /// </summary>
        private void RenderTopBevel(RectRenderItem item)
        {
            var bevel = item.Style.TopBevel;
            var ids = item.BevelGradientIds;
            if (bevel == null || ids == null) return;

            var b = BevelShading.GetInset(bevel, item.Width, item.Height);
            if (b <= 0) return;

            double x0 = item.Left, y0 = item.Top, x1 = item.Left + item.Width, y1 = item.Top + item.Height;
            double ix0 = x0 + b, iy0 = y0 + b, ix1 = x1 - b, iy1 = y1 - b;

            RenderBevelFacet(ids[0], x0, y0, x1, y0, ix1, iy0, ix0, iy0);   //Top
            RenderBevelFacet(ids[1], x0, y1, x1, y1, ix1, iy1, ix0, iy1);   //Bottom
            RenderBevelFacet(ids[2], x0, y0, ix0, iy0, ix0, iy1, x0, y1);   //Left
            RenderBevelFacet(ids[3], x1, y0, ix1, iy0, ix1, iy1, x1, y1);   //Right
        }

        private void RenderBevelFacet(string gradientId, params double[] points)
        {
            OutputStream.Append("<polygon points=\"");
            for (int i = 0; i < points.Length; i += 2)
            {
                if (i > 0) OutputStream.Append(' ');
                OutputStream.Append(points[i].PointToPixelString());
                OutputStream.Append(',');
                OutputStream.Append(points[i + 1].PointToPixelString());
            }
            OutputStream.Append($"\" fill=\"url(#{gradientId})\"/>");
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
