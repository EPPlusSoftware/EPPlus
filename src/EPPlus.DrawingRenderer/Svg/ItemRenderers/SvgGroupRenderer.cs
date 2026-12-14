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
using EPPlus.Fonts.OpenType.GenericFontWidths;
using EPPlus.Fonts.OpenType.Utils;
using System.Globalization;
using System.Text;

namespace EPPlus.DrawingRenderer.Svg
{
    public class SvgGroupRenderer : SvgBaseRenderer<GroupRenderItem> 
    {
        const string transformRotate = "rotate({0})";
        const string transformScale = "scale({0}, {1})";

        IBasicIShapesRenderer<StringBuilder> _shapeRenderer;
        public SvgGroupRenderer(IBasicIShapesRenderer<StringBuilder> shapeRenderer, StringBuilder outputStream) : base(outputStream)
        {
            _shapeRenderer = shapeRenderer;
        }
        internal SvgFontPlan FontPlan { get; set; } = SvgFontPlan.WithoutContext;
        internal string Suffix = "px";
        public override void Render(GroupRenderItem item)
        {
            string combinedTransform = GetCombinedTransformString(item);

            //Neccesary as fallback for e.g. DataLabels
            string fillPropery = "";

            //We may need special handling for fill-color 'none' as it is sometimes transparent and sometimes un-applied.
            if (string.IsNullOrEmpty(item.Style.FillColor) == false)
            {
                fillPropery = $" fill=\"{item.Style.FillColor}\" ";
            }

            OutputStream.Append($"<g class=\"{item.Name}\" {GetTransformOrigin(item)} transform=\"{combinedTransform}\"{fillPropery}" +
                $"{GetDefaultFontAttribute(item)}{SetClip(item)}>");
            foreach (var childItem in item.ChildObjects)
            {
                if (childItem is RenderItem renderItem)
                {
                    _shapeRenderer.Render(renderItem);
                }
                else
                {
                    //Is not render item but its children could contain renderItems
                    //Handle it as if it was a group?
                }
            }

            OutputStream.Append("</g>");
        }

        private string SetClip(GroupRenderItem item)
        {
            if(item.ClipToBounds)
            {
                return $" clip-path=\"url(#{item.Name}_clip)\" ";
            }
            return "";
        }

        string GetCombinedTransformString(GroupRenderItem item)
        {
            string positionStr = "";
            string rotationStr = GetRotationStr(item);
            string scalingStr = GetScalingStr(item);


            //if (item.TranslationOffset != null && (item.TranslationOffset.Left == 0 && item.TranslationOffset.Top == 0) == false)
            //{
            //    positionStr = string.Format(transformTranslate, item.TranslationOffset.Left.PointToPixelString(), item.TranslationOffset.Top.PointToPixelString()) + " ";
            //}

            positionStr = string.Format("translate({0}, {1})", item.Left.PointToPixelString(), item.Top.PointToPixelString()) + " ";

            return positionStr + rotationStr + scalingStr;
        }
        string GetTransformOrigin(GroupRenderItem item)
        {
            string tOrigin = string.Empty;

            if (item.TransformOrigin != null && (item.TransformOrigin.X == 0 && item.TransformOrigin.Y == 0) == false)
            {
                tOrigin = $"transform-origin=\"{item.TransformOrigin.X.PointToPixelString()} {item.TransformOrigin.Y.PointToPixelString()}\"";
            }
            return tOrigin;
        }


        string GetScalingStr(GroupRenderItem item)
        {
            var scaleStr = string.Empty;

            if (item.GroupScale != null)
            {
                scaleStr = string.Format(transformScale, item.GroupScale.X.ToString(CultureInfo.InvariantCulture), item.GroupScale.Y.ToString(CultureInfo.InvariantCulture)) + " ";
            }

            return scaleStr;
        }

        string GetRotationStr(GroupRenderItem item)
        {
            if(double.IsNaN(item.GroupRotation) == false && item.GroupRotation!= 0)
            {
                string rot = item.GroupRotation.ToString(CultureInfo.InvariantCulture);

                if (item.RotationPoint != null && item.RotationPoint != item.TranslationOffset)
                {
                    rot += $", {item.RotationPoint.Left.PointToPixelString()}, {item.RotationPoint.Top.PointToPixelString()}" + " ";
                }

                return string.Format(transformRotate, rot);
            }
            else if (double.IsNaN(item.LocalRotation) == false && item.LocalRotation != 0)
            {
                string rot = item.LocalRotation.ToString(CultureInfo.InvariantCulture);

                if (item.RotationPoint != null && item.RotationPoint != item.TranslationOffset)
                {
                    rot += $", {item.RotationPoint.Left.PointToPixelString()}, {item.RotationPoint.Top.PointToPixelString()}" + " ";
                }

                return string.Format(transformRotate, rot);
            }

            return string.Empty;
        }


        string GetDefaultFontAttribute(GroupRenderItem item)
        {
            string defFontAttributes = "";

            var font = item.GroupDefaultFont;

            if (font != null && string.IsNullOrEmpty(font.Family) == false)
            {
                defFontAttributes = $" font-family=\"{FontPlan.GetFontFamilyAttributeValue(font)}\" " +
                $"font-size=\"{font.Size.ToString(CultureInfo.InvariantCulture)}px\" ";

                if (font.Italic)
                {
                    defFontAttributes += " font-style=\"italic\" ";
                }
                if (font.Bold)
                {
                    defFontAttributes +=" font-weight=\"bold\" ";
                }

            }
            return defFontAttributes;
        }
    }
}
