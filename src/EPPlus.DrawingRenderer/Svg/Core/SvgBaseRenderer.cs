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
using EPPlus.DrawingRenderer.Utils;
using System.Globalization;
using System.Text;

namespace EPPlus.DrawingRenderer.Svg
{
    public abstract class SvgBaseRenderer<T> : BaseRenderer<StringBuilder,T> where T : RenderItem
    {
        protected SvgBaseRenderer(StringBuilder outputStream) : base(outputStream)
        {
            
        }

        /// <summary>
        /// Added to the ids this renderer writes and references, so the ids are unique when several svgs are in the same html page.
        /// See <see cref="SvgRenderOptions.IdPrefix"/>.
        /// </summary>
        internal string IdPrefix { get; set; } = "";

        /// <summary>
        /// The name of a render item, written as a data-name attribute.
        /// </summary>
        /// <param name="name">The name of the render item</param>
        /// <returns>The attribute with a leading and trailing space, or an empty string if the item has no name.</returns>
        internal static string GetNameAttribute(string name)
        {
            if (string.IsNullOrEmpty(name)) return "";
            return $" data-name=\"{EscapeAttributeValue(name)}\" ";
        }

        private static string EscapeAttributeValue(string value)
        {
            return value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
        }

        /// <summary>
        /// Used if you wish to render base to a different string builder first
        /// </summary>
        /// <param name="item"></param>
        /// <param name="sb"></param>
        protected void RenderBaseToSpecified(T item, StringBuilder sb)
        {
            var style = item.Style;
            sb.Append(GetNameAttribute(item.Name));

            if (string.IsNullOrEmpty(style.DefId) == false)
            {
                sb.Append($"id=\"{IdPrefix}{style.DefId}\" ");
            }

            if (string.IsNullOrEmpty(style.FillColor) == false)
            {
                sb.Append($"fill=\"{style.FillColor}\" ");
            }
            //If fill is null it may in e.g. Rect still get the color black which can have an opacity
            if (style.FillOpacity != null && style.FillOpacity != 1)
            {
                sb.Append($"fill-opacity=\"{style.FillOpacity.Value.ToString(CultureInfo.InvariantCulture)}\" ");
            }
            if (string.IsNullOrEmpty(style.FilterName) == false)
            {
                sb.Append($"filter=\"{style.FilterName}\" ");
            }

            if (style.BorderWidth.HasValue)
            {
                if (string.IsNullOrEmpty(style.BorderColor) == false)
                {
                    sb.Append($"stroke=\"{style.BorderColor}\" ");
                }
                var v = style.BorderWidth.Value * Constants.EMU_PER_POINT / Constants.EMU_PER_PIXEL;
                sb.Append($"stroke-width=\"{SvgNumberFormat.ToSvgNumber(v)}\" ");

                if (style.BorderDashArray != null)
                {
                    var BorderDashArrayStr = style.BorderDashArray.Select(x =>
                    SvgNumberFormat.ToSvgNumber(x)).ToArray();

                    sb.Append($"stroke-dasharray=\"" + $"{string.Join(",", BorderDashArrayStr)}\" ");
                }
                if (style.BorderOpacity.HasValue)
                {
                    sb.Append($" stroke-opacity=\"{(Math.Round(style.BorderOpacity.Value * 100)).ToString(CultureInfo.InvariantCulture)}%\" ");
                }
            }

            if (item.TransformOrigin != null)
            {
                sb.Append($" transform-origin=\"{SvgNumberFormat.ToSvgNumber(item.TransformOrigin.X)} {SvgNumberFormat.ToSvgNumber(item.TransformOrigin.Y)}\" ");
            }

            if (style.StrokeMiterLimit.HasValue)
            {
                sb.Append($"stroke-miterlimit =\"{style.StrokeMiterLimit}\" ");
            }
        }

        protected void RenderBase(T item)
        {
            var sb = OutputStream;
            RenderBaseToSpecified(item, sb);
        }
        protected void RenderCompoundItems(T li, double? borderWidth, string color, string filter)
        {
            var style = li.Style;
            var tmpBorderWidth = style.BorderWidth;
            string tmpBorderColor = null;
            style.BorderWidth = borderWidth ?? style.BorderWidth;
            if (string.IsNullOrEmpty(color) == false)
            {
                tmpBorderColor = style.BorderColor;
                style.BorderColor = color;
            }

            RenderBase(li);
            var sb = OutputStream;
            if (style.LineCap != LineCap.Flat)
            {
                sb.AppendFormat(" stroke-linecap=\"{0}\"", style.LineCap == LineCap.Round ? "round" : "square");
            }
            if (style.LineJoin != LineJoin.Miter)
            {
                sb.AppendFormat(" stroke-linejoin=\"{0}\"", style.LineJoin.ToEnumString());
            }

            if (string.IsNullOrEmpty(filter) == false)
            {
                sb.Append(" " + filter);
            }

            sb.AppendFormat("/>");

            style.BorderWidth = tmpBorderWidth;
            if (string.IsNullOrEmpty(color) == false)
            {
                style.BorderColor = tmpBorderColor;
            }
        }
    }
}
