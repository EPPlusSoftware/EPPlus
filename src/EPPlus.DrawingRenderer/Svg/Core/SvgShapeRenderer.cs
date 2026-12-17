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
using DrawingRenderer.Constants;
using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.DrawingRenderer.Svg;
using EPPlus.DrawingRenderer.Svg.Core;
using EPPlus.DrawingRenderer.Utils;
using EPPlus.Export.ImageRenderer.RenderItems.Shared;
using EPPlus.Fonts.OpenType.Utils;
using EPPlus.Graphics;
using EPPlusImageRenderer.Utils;
using OfficeOpenXml.Utils;
using System.Drawing;
using System.Globalization;
using System.Text;

namespace EPPlus.DrawingRenderer
{
    public class SvgShapeRenderer : IShapeRenderer<StringBuilder>
    {
        /// <summary>
        /// The class on the root svg element, which scopes <see cref="TextStyleRule"/> to this svg.
        /// </summary>
        internal const string RootClass = "epplus-svg";

        /// <summary>
        /// Protects the text from css of a host page, so the browser lays out text the way it was
        /// measured. The rule is written in the svg's style element, scoped by <see cref="RootClass"/> so
        /// it applies to nothing else on a page the svg is inlined in, and marked important so it also
        /// wins over host rules that match text and tspan directly (e.g. "* { letter-spacing: 2px }"),
        /// which inherited values do not.
        /// Bold and italic synthesis is allowed: measurement uses the regular font file when a family
        /// has no bold or italic file, and the face is declared with the weight and style of that file,
        /// so the browser synthesizes exactly where no matching face exists, as Excel does. The widths
        /// are kept by textLength either way.
        /// A run with character spacing overrides letter-spacing with an important declaration in its
        /// own style attribute, which wins over this rule.
        /// </summary>
        internal const string TextStyleRule =
            "." + RootClass + " text,." + RootClass + " tspan{" +
            "font-kerning:normal!important;" +
            "font-variant-ligatures:common-ligatures contextual!important;" +
            "letter-spacing:0!important;" +
            "word-spacing:0!important;" +
            "font-synthesis:weight style!important;" +
            "text-rendering:geometricPrecision!important}";

        SvgRenderOptions _options;
        readonly SvgFontPlan _fontPlan;
        /// <summary>
        /// Added to every id in the svg, see <see cref="SvgRenderOptions.IdPrefix"/>.
        /// </summary>
        readonly string _idPrefix;
        public SvgShapeRenderer(BoundingBox bounds, StringBuilder outputStream, SvgRenderOptions options)
            : this(bounds, outputStream, options, null)
        {
        }

        /// <summary>
        /// Creates a renderer that writes font-family stacks with fallback chains and a generic
        /// family, resolved through the render context's font engine, and that embeds the fonts as
        /// subsets when <see cref="SvgRenderOptions.EmbedFonts"/> is set. Pass the render context the
        /// render items were measured with. Without a context only the family and sans-serif are
        /// written and no font is embedded.
        /// </summary>
        public SvgShapeRenderer(BoundingBox bounds, StringBuilder outputStream, SvgRenderOptions options, RenderContext? renderContext)
        {
            _fontPlan = new SvgFontPlan(renderContext, options.EmbedFonts);
            _idPrefix = options.IdPrefix ?? CreateIdPrefix();
            BasicShapesRenderer = new SvgBasicShapesRenderer(outputStream, _fontPlan, _idPrefix);
            _options = options;
            //Override size.
            if (options.Width.HasValue)
            {
                bounds.Width = (double)options.Width;
            }
            if (options.Height.HasValue)
            {
                bounds.Height = (double)options.Height;
            }

            Bounds = bounds;
            OutputStream = outputStream;
        }
        public IBasicIShapesRenderer<StringBuilder> BasicShapesRenderer { get; }

        public StringBuilder OutputStream { get; }

        public BoundingBox Bounds { get; }
        public string ViewBox { get; set; }
        /// <summary>
        /// The items that are measured for content outside the drawing when <see cref="SvgRenderOptions.ExpandToContent"/> is set.
        /// When null, all items are measured. A chart only measures its chart area, as the elements of a chart are clipped to the chart.
        /// </summary>
        public List<Transform>? OverflowItems { get; set; }
        /// <summary>
        /// How far the content reaches outside the drawing, in points. Set by <see cref="Render(List{Transform})"/>.
        /// The svg is this much larger than the drawing on each side, with the drawing at 0,0 in the coordinates of the svg.
        /// Always empty when <see cref="SvgRenderOptions.ExpandToContent"/> is false.
        /// </summary>
        public SvgOverflow Overflow { get; private set; } = new SvgOverflow();
        /// <summary>
        /// The filter region for the effects that reach outside the item, set when the svg is larger than the drawing.
        /// Empty when the default region is used.
        /// </summary>
        string _filterRegion = "";
        public bool Render(List<Transform> items)
        {
            //All numbers in the svg are rounded to the decimals of the options while rendering.
            using (SvgNumberFormat.Begin(_options.CoordinateDecimals))
            {
                return RenderItems(items);
            }
        }

        private bool RenderItems(List<Transform> items)
        {
            OutputStream.Clear();
            SetOverflow(items);
            OutputStream.Append($"<svg {_options.SvgSize.Width.ToAttributeString("width", GetSvgWidth())} {_options.SvgSize.Height.ToAttributeString("height", GetSvgHeight())} xmlns=\"http://www.w3.org/2000/svg\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" xml:space=\"default\" overflow=\"hidden\"{GetViewBoxAttr()} class=\"{RootClass}\">");
            PreRender(items);
            foreach (var item in items)
            {
                if (item is RenderItem renderItem)
                    switch (renderItem.Type)
                    {
                        case RenderItemType.Group:
                            BasicShapesRenderer.GroupRenderer.Render((GroupRenderItem)item);
                            break;
                        case RenderItemType.Line:
                            BasicShapesRenderer.LineRenderer.Render((LineRenderItem)item);
                            break;
                        case RenderItemType.Rect:
                            BasicShapesRenderer.RectangleRenderer.Render((RectRenderItem)item);
                            break;
                        case RenderItemType.Ellipse:
                            BasicShapesRenderer.EllipseRenderer.Render((EllipseRenderItem)item);
                            break;
                        case RenderItemType.Path:
                            BasicShapesRenderer.PathRenderer.Render((PathRenderItem)item);
                            break;
                        case RenderItemType.Paragraph:
                            BasicShapesRenderer.ParagraphRenderer.Render((ParagraphRenderItem)item);
                            break;
                        case RenderItemType.UseReference:
                            BasicShapesRenderer.UseReferenceRenderer.Render((UseReferenceRenderItem)item);
                            break;
                    }
            }
            OutputStream.AppendLine("</svg>");
            return true;
        }

        /// <summary>
        /// A unique prefix for the ids of one svg. Starts with a letter, as an xml id must.
        /// </summary>
        private static string CreateIdPrefix()
        {
            return "e" + Guid.NewGuid().ToString("N").Substring(0, 8) + "_";
        }

        /// <summary>
        /// Measures the content outside the drawing and sets the filter region for it.
        /// </summary>
        private void SetOverflow(List<Transform> items)
        {
            Overflow = _options.ExpandToContent ? SvgContentBounds.GetOverflow(OverflowItems ?? items, Bounds.Width, Bounds.Height) : new SvgOverflow();
            _filterRegion = "";
            if (Overflow.IsEmpty == false)
            {
                //A filter in user space gets a region of -10% to 110% of the viewport by default, counted from 0,0 and not from the start of the viewBox.
                //The region is moved to cover the overflow on the left and top as well, keeping the 10% for items inside groups.
                var w = GetSvgWidth();
                var h = GetSvgHeight();
                var x = -(Overflow.Left.PointToPixel() / w + 0.1) * 100;
                var y = -(Overflow.Top.PointToPixel() / h + 0.1) * 100;
                _filterRegion = $" x=\"{x.ToString("0.###", CultureInfo.InvariantCulture)}%\" y=\"{y.ToString("0.###", CultureInfo.InvariantCulture)}%\" width=\"120%\" height=\"120%\"";
            }
        }

        /// <summary>
        /// The width of the svg in pixels. When the svg is expanded to its content, the width is rounded up, and the viewBox has the same width, so one unit is one pixel.
        /// </summary>
        private double GetSvgWidth()
        {
            if (_options.ExpandToContent == false) return Math.Round(Bounds.Width.PointToPixel());
            return Math.Ceiling((Bounds.Width + Overflow.Left + Overflow.Right).PointToPixel() - 0.001);
        }

        /// <summary>
        /// The height of the svg in pixels, see <see cref="GetSvgWidth"/>.
        /// </summary>
        private double GetSvgHeight()
        {
            if (_options.ExpandToContent == false) return Math.Round(Bounds.Height.PointToPixel());
            return Math.Ceiling((Bounds.Height + Overflow.Top + Overflow.Bottom).PointToPixel() - 0.001);
        }

        private string GetViewBoxAttr()
        {
            if (string.IsNullOrEmpty(ViewBox) && _options.ExpandToContent)
            {
                //The drawing stays at 0,0. The viewBox starts at the overflow on the left and top, and has the size of the svg in pixels.
                return $" viewBox=\"{(-Overflow.Left).ToSvgPixels()} {(-Overflow.Top).ToSvgPixels()} {SvgNumberFormat.ToSvgNumber(GetSvgWidth())} {SvgNumberFormat.ToSvgNumber(GetSvgHeight())}\"";
            }
            if (string.IsNullOrEmpty(ViewBox)) return $" viewBox=\"0 0 {Math.Round(Bounds.Width + 1,0).ToSvgPixels()} {Math.Round(Bounds.Height + 1).ToSvgPixels()}\""; // +1 here is to make sure outer borders are not clipped. This should be fixed for when the full calculation for the viewbox is implemented. For now, we just add 1 pixel to the width and height to make sure the outer border is not clipped.
            return $" viewBox=\"{ViewBox}\"";
        }

        public void PreRenderGroup(List<Transform> items, StringBuilder defSb, HashSet<string> hs, ref int ix)
        {
            foreach (var t in items)
            {
                if (t is RenderItem item)
                {
                    if (item is GroupRenderItem group)
                    {
                        if(group.ClipToBounds )
                        {
                            if(string.IsNullOrEmpty(group.Name))
                            {
                                group.Name = $"Group{ix}";
                            }
                            var clipId = $"{_idPrefix}{group.Name}_clip";
                            var m = group.ClipMargin;
                            defSb.AppendLine($"<clipPath id=\"{clipId}\"><rect x=\"{(-m).ToSvgPixels()}\" y=\"{(-m).ToSvgPixels()}\" width=\"{(group.ClippingRecangle.Width + 2 * m).ToSvgPixels()}\" height=\"{(group.ClippingRecangle.Height + 2 * m).ToSvgPixels()}\"/></clipPath>");
                            hs.Add(clipId);
                        }
                        PreRenderGroup(group.ChildObjects, defSb, hs, ref ix);
                    }
                    else
                    {
                        WriteDefsForRenderItem(defSb, hs, ref ix, item);
                    }
                }
            }
        }


        public bool PreRender(List<Transform> items)
        {
            var defSb = new StringBuilder();
            var hs = new HashSet<string>();
            var ix = 1;

            // The fonts are planned from all text of the svg before anything is written. The style
            // element declares the embedded subsets, then the rule that protects the text from host css.
            _fontPlan.BeginCollect();
            CollectText(items);
            _fontPlan.Build();
            defSb.Append("<style>");
            _fontPlan.AppendFontFaceRules(defSb);
            defSb.Append(TextStyleRule);
            defSb.Append("</style>");

            PreRenderGroup(items, defSb, hs, ref ix);

            if (defSb.Length > 0)
            {
                OutputStream.Append("<defs>");
                OutputStream.Append(defSb);
                OutputStream.Append("</defs>");
            }

            return true;
        }

        /// <summary>
        /// Adds the text of the render items to the font plan, and registers the default fonts of
        /// groups and paragraphs, which have no text of their own but get a font-family stack.
        /// </summary>
        void CollectText(List<Transform> items)
        {
            foreach (var t in items)
            {
                if (t is GroupRenderItem group)
                {
                    _fontPlan.AddText(group.GroupDefaultFont, null);
                    CollectText(group.ChildObjects);
                }
                else if (t is ParagraphRenderItem paragraph)
                {
                    _fontPlan.AddText(paragraph.DefaultParagraphFont, null);
                    if (paragraph.Runs != null)
                    {
                        foreach (var run in paragraph.Runs)
                        {
                            _fontPlan.AddText(run._measurementFont, GetOutputText(run));
                        }
                    }
                }
                else if (t is TextRunRenderItem run)
                {
                    _fontPlan.AddText(run._measurementFont, GetOutputText(run));
                }
            }
        }

        /// <summary>
        /// The characters the run is written with: in small caps the lowercase letters are written as
        /// capitals, so the embedded subset needs those glyphs.
        /// </summary>
        static string GetOutputText(TextRunRenderItem run)
        {
            return run._smallCaps && run.CurrentText != null ? run.CurrentText.ToUpperInvariant() : run.CurrentText;
        }

        Dictionary<string, string> _defsCache = new Dictionary<string, string>();
        private void WriteDefsForRenderItem(StringBuilder defSb, HashSet<string> hs, ref int ix, RenderItem item)
        {
            string filter = "";
            var style = item.Style;
            if (style.GradientFill != null)
            {
                var key = style.GradientFill.GetKey();
                if (_defsCache.TryGetValue(key, out string? name) == false)
                {
                    name = WriteGradient($"{_idPrefix}Gradient{ix}", defSb, hs, item, style.GradientFill, style.FillColorSource);
                    _defsCache[key] = name;
                }
                style.FillColor = $"Url(#{name})";
            }
            else if (style.PatternFill != null)
            {
                var key = style.PatternFill.GetKey();
                if (_defsCache.TryGetValue(key, out string? name) == false)
                {
                    name = WritePattern($"{_idPrefix}Pattern{style.PatternFill.PatternType}{ix}", defSb, hs, style.PatternFill, style.FillColorSource);
                    _defsCache[key] = name;
                }
                style.FillColor = $"Url(#{name})";
            }
            else if (style.BlipFill != null)
            {
                var key = style.BlipFill.GetKey() + style.FillColorSource;

                if (_defsCache.TryGetValue(key, out string? name) == false)
                {
                    if (style.FillColorSource != PathFillMode.Norm)
                    {                        
                        style.FilterName = $"Url(#{name})";
                    }

                    name = WriteBlip($"{_idPrefix}Blip", defSb, hs, item, name, ref filter);
                    _defsCache[key] = name;
                }
                style.FillColor = $"Url(#{name})";
            }
            if (style.BorderGradientFill != null)
            {
                var key = style.BorderGradientFill.GetKey() + item.UniqueKey;
                if (_defsCache.TryGetValue(key, out string? name) == false)
                {
                    name = WriteGradient($"{_idPrefix}StrokeGradient{ix}", defSb, hs, item, style.BorderGradientFill, style.BorderColorSource);
                    _defsCache[key] = name;
                }
                style.BorderColor = $"Url(#{name})";
            }
            //A scaled or skewed shadow is drawn as a separate shape under a rectangle (see SvgRectRenderer), with a blur filter of its own.
            var shadow = style.OuterShadowEffect;
            var drawShadowSeparately = shadow != null && shadow.HasTransform && item is RectRenderItem;
            if (drawShadowSeparately)
            {
                var blur = (shadow.BlurRadius ?? 0D) / 3;
                var blurKey = "ShadowBlur " + blur.ToString(CultureInfo.InvariantCulture);
                if (_defsCache.TryGetValue(blurKey, out string? blurName) == false)
                {
                    blurName = $"{_idPrefix}ShadowBlur{ix}";
                    _defsCache[blurKey] = blurName;
                    defSb.Append($"<filter id=\"{blurName}\" filterUnits=\"userSpaceOnUse\"{_filterRegion}><feGaussianBlur stdDeviation=\"{blur.ToSvgPixels()}\"/></filter>");
                }
                shadow.BlurFilterName = blurName;
            }
            if (string.IsNullOrEmpty(filter) && (style.TopBevel != null || style.GlowColor != null || style.InnerShadowEffect != null || (shadow != null && drawShadowSeparately == false)))
            {
                var key = style.GetFilterKey() + (drawShadowSeparately ? " noShadow" : "");
                if (_defsCache.TryGetValue(key, out string? name))
                {
                    style.FilterName = $"Url(#{name})";
                }
                else if (string.IsNullOrEmpty(style.FilterName))
                {
                    name = _idPrefix + GetFilterName(ix);
                    _defsCache[key] = name;
                    style.FilterName = $"Url(#{name})";
                    filter = GetEffectFilter(name, style, drawShadowSeparately == false, _filterRegion);
                }
            }
            if (string.IsNullOrEmpty(filter) == false)
            {
                defSb.Append(filter + "</filter>");
            }
            ix++;
        }

        /// <summary>
        /// Gets the filter for the bevel, inner shadow, glow and outer shadow of an item, without the end tag.
        /// The bevel shades the source graphic first, then the inner shadow is drawn inside its edges. The glow and outer shadow are applied to the result.
        /// </summary>
        private static string GetEffectFilter(string name, RenderItemStyle style, bool includeShadow, string filterRegion)
        {
            var sb = new StringBuilder();
            //A glow or shadow reaches outside the item. The default filter region (10% around the bounding box) clips it,
            //which cuts the blur off on the sides of narrow items such as columns. userSpaceOnUse uses the whole viewport instead.
            //The inner shadow is made from the inverted alpha, which must cover the area its offset and blur move into the item,
            //so it also uses the whole viewport. When the svg is larger than the drawing, the region is set to cover the whole svg (see SetOverflow).
            sb.Append(style.GlowColor != null || style.InnerShadowEffect != null || (style.OuterShadowEffect != null && includeShadow) ? $"<filter id=\"{name}\" filterUnits=\"userSpaceOnUse\"{filterRegion}>" : $"<filter id=\"{name}\">");
            var source = "SourceGraphic";
            if (style.TopBevel != null)
            {
                sb.Append(SvgBevelFilter.GetPrimitives(style.TopBevel, BevelLightRig.Get(style.TopBevel), "bevel"));
                source = "bevel";
            }
            if (style.InnerShadowEffect != null)
            {
                sb.Append(GetInnerShadowPrimitives(style.InnerShadowEffect, source, "inner"));
                source = "inner";
            }
            if (style.GlowColor != null)
            {
                double stdev = (style.GlowRadius ?? 0) / 4D;
                sb.Append($"<feMorphology in=\"SourceAlpha\" operator=\"dilate\" radius=\"{stdev.ToString("#.###", CultureInfo.InvariantCulture)}\" result=\"thick\"/>" +
                          $"<feGaussianBlur in=\"thick\" stdDeviation=\"{stdev.ToString("#.###", CultureInfo.InvariantCulture)}\" result=\"blur\"/>" +
                          $"<feFlood flood-color=\"{style.GlowColor}\" flood-opacity=\"{style.GlowOpacity}%\" result=\"glowColor\"/>" +
                          $"<feComposite in=\"glowColor\" in2=\"blur\" operator=\"in\" result=\"coloredBlur\"/>" +
                          $"<feMerge result=\"glow\"><feMergeNode in=\"coloredBlur\"/><feMergeNode in=\"{source}\"/></feMerge>");
                source = "glow";
            }
            if (style.OuterShadowEffect != null && includeShadow)
            {
                style.GetOuterShadowColor(out string shadowColor, out double opacity);
                var dx = Math.Round(style.OuterShadowEffect.Distance * Math.Cos(MathHelper.Radians(style.OuterShadowEffect.Direction ?? 0D)), 2);
                var dy = Math.Round(style.OuterShadowEffect.Distance * Math.Sin(MathHelper.Radians(style.OuterShadowEffect.Direction ?? 0D)), 2);
                var blurRadius = (style.OuterShadowEffect.BlurRadius ?? 0D) / 3;
                sb.Append($"<feDropShadow in=\"{source}\" dx=\"{dx.ToSvgPixels()}\" dy=\"{dy.ToSvgPixels()}\" stdDeviation=\"{blurRadius.ToSvgPixels()}\" flood-color=\"{shadowColor}\" flood-opacity=\"{opacity.ToString("N2", CultureInfo.InvariantCulture)}\" />");
            }
            return sb.ToString();
        }

        /// <summary>
        /// The primitives of an inner shadow: the inverted alpha of the item is blurred, offset and colored,
        /// then clipped to the item and drawn on top of it. The offset and blur are the same as for the outer shadow.
        /// </summary>
        /// <param name="shadow">The inner shadow</param>
        /// <param name="source">The input with the item, for example SourceGraphic or the result of the bevel</param>
        /// <param name="result">The name of the result</param>
        private static string GetInnerShadowPrimitives(RenderShadowEffect shadow, string source, string result)
        {
            RenderItemStyle.GetShadowColor(shadow, out string shadowColor, out double opacity);
            //The dark edge of an inner shadow is on the side the direction points to (dir 90 gives a dark bottom edge), so the inverted alpha is moved against the direction.
            var dx = -Math.Round(shadow.Distance * Math.Cos(MathHelper.Radians(shadow.Direction ?? 0D)), 2);
            var dy = -Math.Round(shadow.Distance * Math.Sin(MathHelper.Radians(shadow.Direction ?? 0D)), 2);
            var blurRadius = (shadow.BlurRadius ?? 0D) / 3;
            return $"<feComponentTransfer in=\"SourceAlpha\" result=\"isInv\"><feFuncA type=\"table\" tableValues=\"1 0\"/></feComponentTransfer>" +
                   $"<feGaussianBlur in=\"isInv\" stdDeviation=\"{blurRadius.ToSvgPixels()}\" result=\"isBlur\"/>" +
                   $"<feOffset in=\"isBlur\" dx=\"{dx.ToSvgPixels()}\" dy=\"{dy.ToSvgPixels()}\" result=\"isOff\"/>" +
                   $"<feFlood flood-color=\"{shadowColor}\" flood-opacity=\"{opacity.ToString("0.##", CultureInfo.InvariantCulture)}\" result=\"isColor\"/>" +
                   $"<feComposite in=\"isColor\" in2=\"isOff\" operator=\"in\" result=\"isShadow\"/>" +
                   $"<feComposite in=\"isShadow\" in2=\"SourceAlpha\" operator=\"in\" result=\"isClip\"/>" +
                   $"<feMerge result=\"{result}\"><feMergeNode in=\"{source}\"/><feMergeNode in=\"isClip\"/></feMerge>";
        }

        private static string GetFilterName(int ix)
        {
            return $"item{ix}Filter";
        }

        private string WriteBlip(string namePrefix, StringBuilder defSb, HashSet<string> hs, RenderItem item, string filterName, ref string filter)
        {
            var style = item.Style;
            var name = $"{namePrefix}";
            var fillMode = style.FillColorSource;
            if (fillMode != PathFillMode.Norm)
            {
                if (hs.Contains(style.FilterName) == false)
                {
                    switch (fillMode)
                    {
                        case PathFillMode.Lighten:
                            filter = $"<filter id=\"{filterName}\"><feColorMatrix type=\"matrix\"\r\n values=\"0.6 0 0 0 0.4\r\n0 0.6 0 0 0.4\r\n0 0 0.6 0 0.4\r\n0 0 0 1 0\" />";
                            break;
                        case PathFillMode.LightenLess:
                            filter = $"<filter id=\"{filterName}\"><feColorMatrix type=\"matrix\"\r\n values=\"0.804 0 0 0 0.196\r\n0 0.804 0 0 0.196\r\n0 0 0.804 0 0.196\r\n0 0 0 1 0\" />";
                            break;
                        case PathFillMode.DarkenLess:
                            filter = $"<filter id=\"{filterName}\"><feColorMatrix type=\"matrix\"\r\n values=\"0.804 0 0 0 0\r\n0 0.804 0 0 0\r\n0 0 0.804 0 0\r\n0 0 0 1 0\" />";
                            break;
                        case PathFillMode.Darken:
                            filter = $"<filter id=\"{filterName}\"><feColorMatrix type=\"matrix\"\r\n values=\"0.6 0 0 0 0\r\n0 0.6 0 0 0\r\n0 0 0.6 0 0\r\n0 0 0 1 0\" />";
                            break;
                    }
                }
                hs.Add(style.FilterName);
            }

            if (hs.Contains(name)) return name;
            hs.Add(name);

            defSb.Append($"<pattern id=\"{name}\" width=\"{style.BlipFill.ImageBounds.Width}\" height=\"{style.BlipFill.ImageBounds.Height}\" patternUnits=\"userSpaceOnUse\">");
            defSb.Append($"<image xlink:href=\"{GetImageAsHref(style.BlipFill)}\" {SetStretchTileProps(style.BlipFill)} />");
            defSb.Append($"</pattern>");
            return name;
        }
        private string WriteGradient(string namePrefix, StringBuilder defSb, HashSet<string> hs, RenderItem item, RenderGradientFill? gradientFill, PathFillMode fillMode)
        {
            var name = GetGradientName(namePrefix, fillMode, gradientFill);

            if (gradientFill.ShadePath == ShadePath.Linear && hs.Contains(name) == false)
            {
                hs.Add(name);
                var grUnits = gradientFill.UserSpaceOnUse != UserSpaceSettings.ObjectBoundingBox ? " gradientUnits=\"userSpaceOnUse\"" : "";
                var xy = GetXy(item, gradientFill.UserSpaceOnUse, gradientFill.LinearSettings?.Angle);
                defSb.Append($"<linearGradient id=\"{name}\"{grUnits} {xy}>");
                SetStopColors(defSb, gradientFill, fillMode);
                defSb.Append("</linearGradient>");
            }
            else if (hs.Contains(name) == false)
            {
                hs.Add(name);
                defSb.Append($"<radialGradient id=\"{name}\" {GetScaling(gradientFill, item)}>");
                SetStopColors(defSb, gradientFill, fillMode);
                defSb.Append($"</radialGradient>");
            }

            return name;
        }

        private string GetGradientName(string namePrefix, PathFillMode fillMode, RenderGradientFill? gradientFill)
        {
            //if(gradientFill?.UserSpaceOnUse==UserSpaceSettings.UserSpaceOnUse_Parent || gradientFill?.LinearSettings?.Angle!=0)
            //{
            //    return $"{namePrefix}{fillMode}";
            //}
            return $"{namePrefix}{fillMode}";
        }

        private string WritePattern(string namePrefix, StringBuilder defSb, HashSet<string> hs, RenderPatternFill patternFill, PathFillMode fillMode)
        {
            var name = $"{namePrefix}{fillMode}";
            var afc = ColorUtils.GetAdjustedColor(fillMode, patternFill.ForegroundColor);
            var abc = ColorUtils.GetAdjustedColor(fillMode, patternFill.BackgroundColor);
            switch (patternFill.PatternType)
            {
                case FillPatternStyle.Pct5:
                    SetPatternHalf(defSb, name, afc, abc, 10, 10);
                    break;
                case FillPatternStyle.Pct10:
                    SetPatternHalf(defSb, name, afc, abc, 10, 5);
                    break;
                case FillPatternStyle.Pct20:
                    SetPatternHalf(defSb, name, afc, abc, 4, 4);
                    break;
                case FillPatternStyle.Pct25:
                    SetPatternHalf(defSb, name, afc, abc, 4, 2);
                    break;
                case FillPatternStyle.Pct30:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.Pct30);
                    break;
                case FillPatternStyle.Pct40:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.Pct40);
                    break;
                case FillPatternStyle.Pct50:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.Pct50);
                    break;
                case FillPatternStyle.Pct60:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.Pct60);
                    break;
                case FillPatternStyle.Pct70:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.Pct70);
                    break;
                case FillPatternStyle.Pct75:
                    SetPatternHalf(defSb, name, abc, afc, 4, 2);
                    break;
                case FillPatternStyle.Pct80:
                    SetPatternHalf(defSb, name, abc, afc, 4, 4);
                    break;
                case FillPatternStyle.Pct90:
                    SetPatternHalf(defSb, name, abc, afc, 10, 5);
                    break;
                case FillPatternStyle.LtHorz:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.LtHorz);
                    break;
                case FillPatternStyle.LtVert:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.LtVert);
                    break;
                case FillPatternStyle.LtUpDiag:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.LtUpDiag);
                    break;
                case FillPatternStyle.LtDnDiag:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.LtDnDiag);
                    break;
                case FillPatternStyle.DkVert:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.DkVert);
                    break;
                case FillPatternStyle.DkHorz:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.DkHorz);
                    break;
                case FillPatternStyle.DkUpDiag:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.DkUpDiag);
                    break;
                case FillPatternStyle.DkDnDiag:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.DkDnDiag);
                    break;
                case FillPatternStyle.WdUpDiag:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.WdUpDiag);
                    break;
                case FillPatternStyle.WdDnDiag:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.WdDnDiag);
                    break;
                case FillPatternStyle.NarVert:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.NarVert);
                    break;
                case FillPatternStyle.NarHorz:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.NarHorz);
                    break;
                case FillPatternStyle.Vert:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.Vert);
                    break;
                case FillPatternStyle.Horz:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.Horz);
                    break;
                case FillPatternStyle.DashDnDiag:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.DashDnDiag);
                    break;
                case FillPatternStyle.DashUpDiag:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.DashUpDiag);
                    break;
                case FillPatternStyle.DashHorz:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.DashHorz);
                    break;
                case FillPatternStyle.DashVert:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.DashVert);
                    break;
                case FillPatternStyle.SmConfetti:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.SmConfetti);
                    break;
                case FillPatternStyle.LgConfetti:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.LgConfetti);
                    break;
                case FillPatternStyle.ZigZag:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.ZigZag);
                    break;
                case FillPatternStyle.Wave:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.Wave);
                    break;
                case FillPatternStyle.DiagBrick:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.DiagBrick);
                    break;
                case FillPatternStyle.HorzBrick:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.HorzBrick);
                    break;
                case FillPatternStyle.Weave:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.Weave);
                    break;
                case FillPatternStyle.Plaid:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.Plaid);
                    break;
                case FillPatternStyle.Divot:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.Divot);
                    break;
                case FillPatternStyle.DotGrid:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.DotGrid);
                    break;
                case FillPatternStyle.DotDmnd:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.DotDmnd);
                    break;
                case FillPatternStyle.Shingle:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.Shingle);
                    break;
                case FillPatternStyle.Trellis:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.Trellis);
                    break;
                case FillPatternStyle.Sphere:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.Sphere);
                    break;
                case FillPatternStyle.SmGrid:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.SmGrid);
                    break;
                case FillPatternStyle.LgGrid:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.LgGrid);
                    break;
                case FillPatternStyle.SmCheck:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.SmCheck);
                    break;
                case FillPatternStyle.LgCheck:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.LgCheck);
                    break;
                case FillPatternStyle.OpenDmnd:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.OpenDmnd);
                    break;
                case FillPatternStyle.SolidDmnd:
                    SetPatternArray(defSb, name, afc, abc, PatternArrays.SolidDmnd);
                    break;
                default:
                    break;
            }
            return name;
        }
        /// <summary>
        /// Sets the pattern to the size with one point top-left and on point middle (x/y).
        /// </summary>
        /// <param name="defSb"></param>
        /// <param name="name"></param>
        /// <param name="afc"></param>
        /// <param name="abc"></param>
        /// <param name="width"></param>
        /// <param name="height"></param>
        private static void SetPatternHalf(StringBuilder defSb, string name, Color afc, Color abc, int width, int height)
        {
            defSb.Append($"<pattern id=\"{name}\" width=\"{width}\" height=\"{height}\" patternUnits=\"userSpaceOnUse\">");


            defSb.Append($"<rect width=\"{width}\" height=\"{height}\" {WriteFillColor(abc)}");
            defSb.Append("/>");
            defSb.Append($"<rect x=\"0\" y=\"0\" width=\"1\" height=\"1\"/>");
            defSb.Append($"<rect x=\"{Math.Round(width / 2D, 0)}\" y=\"{Math.Round(height / 2D, 0)}\" width=\"1\" height=\"1\" {WriteFillColor(afc)}/>");
            defSb.Append($"</pattern>");
        }

        private static object WriteFillColor(Color c)
        {
            double opacity = -1;
            if (c.A < 255 && c != Color.Empty)
            {
                opacity = c.A / 255D * 100;
            }
            if (opacity == -1)
            {
                return $"fill=\"#{c.To6CharHexString()}\"";
            }
            else
            {
                return $"fill=\"#{c.To6CharHexString()}\" fill-opacity=\"{opacity}%\"";
            }
        }

        private static void SetPatternArray(StringBuilder defSb, string name, Color afc, Color abc, short[][] pathArray)
        {
            var height = pathArray.GetLength(0);
            var width = pathArray[0].GetLength(0);
            defSb.Append($"<pattern id=\"{name}\" width=\"{width}\" height=\"{height}\" patternUnits=\"userSpaceOnUse\">");
            defSb.Append($"<rect width=\"{width}\" height=\"{height}\" {WriteFillColor(abc)}/>");
            for (int y = 0; y < height; y++)
            {
                for (int x = 0; x < width; x++)
                {
                    if (pathArray[y][x] == 1)
                    {
                        defSb.Append($"<rect x=\"{x}\" y=\"{y}\" width=\"1\" height=\"1\" {WriteFillColor(afc)}/>");
                    }
                }
            }
            defSb.Append($"</pattern>");
        }

        //private string GetScaling(RenderGradientFill gradientFill)
        //{
        //    var sb = new StringBuilder();
        //    var t = gradientFill.FocusPoint.TopOffset / 100;
        //    var b = gradientFill.FocusPoint.BottomOffset / 100;
        //    var l = gradientFill.FocusPoint.LeftOffset / 100;
        //    var r = gradientFill.FocusPoint.RightOffset / 100;

        //    var tt = gradientFill.TileRectangle.TopOffset / 100;
        //    var tb = gradientFill.TileRectangle.BottomOffset / 100;
        //    var tl = gradientFill.TileRectangle.LeftOffset / 100;
        //    var tr = gradientFill.TileRectangle.RightOffset / 100;

        //    var dy = Math.Abs(t - b);
        //    var dx = Math.Abs(l - r);
        //    //var scaleTo = Math.Min(dy, dx);
        //    //var mult = 0.5 + (scaleTo / 2);
        //    var cx = Bounds.Width * l;
        //    var cy = Bounds.Height * t;
        //    //var radX = Math.Abs((t - b )) * _svgDrawing.FontSize.Item1;
        //    //var radY = Math.Abs((l - r)) * _svgDrawing.FontSize.Item2;
        //    var rx = Bounds.Width * 0.5 * (Math.Abs(t - tb) + Math.Abs(b - tt));
        //    var ry = Bounds.Height * 0.5 * (Math.Abs(l - tr) + Math.Abs(r - tl));

        //    var rad = Math.Sqrt(rx * rx + ry * ry);

        //    sb.Append($"cx=\"{cx.ToString(CultureInfo.InvariantCulture)}\" cy=\"{cy.ToString(CultureInfo.InvariantCulture)}\" ");

        //    //if(tt-tb != 0)
        //    //{
        //    //    sb.Append($"fy=\"{fy.ToString(CultureInfo.InvariantCulture)}\" ");
        //    //}
        //    if (dy > 0 && dy < 1)
        //    {
        //        var fy = cy * (1 + dy);
        //        sb.Append($"fy=\"{fy.ToString(CultureInfo.InvariantCulture)}\" ");
        //    }

        //    if (dx > 0 && dx < 1)
        //    {
        //        var fx = cx * (1 + dx);
        //        sb.Append($"fx=\"{fx.ToString(CultureInfo.InvariantCulture)}\" ");
        //    }
        //    sb.Append($"r=\"{rad.ToString(CultureInfo.InvariantCulture)}\" ");
        //    sb.Append($"gradientUnits=\"userSpaceOnUse\" spreadMethod=\"pad\" gradientTransform=\"matrix(1 0 0 1 1 1)\" ");

        //    return sb.ToString();
        //}
        private string GetScaling(RenderGradientFill g, RenderItem item)
        {
            // fillToRect: insets as a fraction of the shape bounds
            double l = g.FocusPoint.LeftOffset / 100d, t = g.FocusPoint.TopOffset / 100d,
                   r = g.FocusPoint.RightOffset / 100d, b = g.FocusPoint.BottomOffset / 100d;

            // tileRect: insets, negative = extends outside the shape
            double x0 = g.TileRectangle.LeftOffset / 100d,
                   y0 = g.TileRectangle.TopOffset / 100d,
                   x1 = 1 - g.TileRectangle.RightOffset / 100d,
                   y1 = 1 - g.TileRectangle.BottomOffset / 100d;

            // Center of the focus rectangle
            var cx = (l + (1 - r)) / 2;
            var cy = (t + (1 - b)) / 2;

            // Radius = distance to the farthest tile corner
            var dx = Math.Max(cx - x0, x1 - cx);
            var dy = Math.Max(cy - y0, y1 - cy);
            var rad = Math.Sqrt(dx * dx + dy * dy);

            string geometry = $"cx=\"{cx.ToInvariantString()}\" cy=\"{cy.ToInvariantString()}\" r=\"{rad.ToInvariantString()}\" ";
            if (g.UserSpaceOnUse == UserSpaceSettings.ObjectBoundingBox)
            {
                return geometry + "gradientUnits=\"objectBoundingBox\" spreadMethod=\"pad\" ";
            }
            else
            {
                BoundingBox bb;
                if(g.UserSpaceOnUse == UserSpaceSettings.UserSpaceOnUse_Object)
                {
                    bb = item;
                }
                else if(g.UserSpaceOnUse  == UserSpaceSettings.UserSpaceOnUse_Parent)
                {
                    bb = (BoundingBox)item.Parent;
                    //bb = item;
                }
                else
                {
                    bb = (BoundingBox)item.Parent;
                    while(bb.Parent!=null)
                    {
                        bb = (BoundingBox)bb.Parent;
                    }
                }
                var w = Math.Max(bb.Width, 0.001);
                var h = Math.Max(bb.Height, 0.001);

                // Keeps the 0..1 geometry and maps it onto the reference box,
                // so the result looks the same as objectBoundingBox on that box.
                return geometry +
                       "gradientUnits=\"userSpaceOnUse\" " +
                       $"gradientTransform=\"matrix({w.ToSvgPixels()} 0 0 {h.ToSvgPixels()} {bb.Left.ToSvgPixels()} {bb.Top.ToSvgPixels()})\" " +
                       "spreadMethod=\"pad\" ";
            }
        }
        private void SetStopColors(StringBuilder defSb, RenderGradientFill gradientFill, PathFillMode fillMode)
        {
            //Svg requires starting at 0 and moving towards 100% Excel sometimes starts at 100
            //Sort to get around that
            var sortedGradientColors = gradientFill.Colors.OrderBy(x => x.Position);

            foreach (var c in sortedGradientColors)
            {
                var color = ColorUtils.GetAdjustedColor(fillMode, c.Color);
                // TODO: check if ix should be increased...?
                var op = c.Opacity;
                defSb.Append($"<stop offset=\"{c.Position}%\" stop-color=\"#{color.To6CharHexString()}\" {(op == 1 ? "" : "stop-opacity=\"" + (op * 100).ToString("N0") + "%\"")} />");
            }
        }

        private string GetXy(RenderItem item, UserSpaceSettings userSpace, double? angle)
        {
            if (userSpace != UserSpaceSettings.ObjectBoundingBox)
            {
                double theta = MathHelper.Radians((angle ?? 90) % 360);

                double l, t;
                switch (userSpace)
                {
                    case UserSpaceSettings.UserSpaceOnUse_Object:
                        l = item.Left;
                        t = item.Top;
                        break;
                    case UserSpaceSettings.UserSpaceOnUse_Parent:
                        l = item.Left;
                        t = item.Top;
                        break;
                    case UserSpaceSettings.UserSpaceOnUse_Global:
                        l = item.Left;
                        t = item.Top;
                        break;
                    default:
                        l = t = 0;
                        break;
                }

                var w = item.Width;
                var h = item.Height;

                double dx = Math.Cos(theta);
                double dy = Math.Sin(theta);
                double length = w * Math.Abs(dx) + h * Math.Abs(dy);

                double cx = l + w / 2.0;
                double cy = t + h / 2.0;

                double halfX = (length / 2.0) * dx;
                double halfY = (length / 2.0) * dy;

                double x1 = cx - halfX, y1 = cy - halfY;
                double x2 = cx + halfX, y2 = cy + halfY;

                if(item.Style.DefId == "xGridLine" || item.Style.DefId == "xMajorGridLine")
                {
                    //If global, has to stretch the whole length.
                    //This case is special because it stretches in the same direction as the attempted gradient
                    x1 = item.Left;
                    x2 = w - x1;
                }

                return $" x1=\"{(x1).ToSvgPixels()}\" x2=\"{(x2).ToSvgPixels()}\" y1=\"{y1.ToSvgPixels()}\" y2=\"{y2.ToSvgPixels()}\"";
            }
            else if (angle.HasValue && angle != 0)
            {
                    var x1 = 0D;
                    var x2 = 0D;
                    var y1 = 0D;
                    var y2 = 0D;
                    angle %= 360;
                    if (angle <= 90)
                    {
                        x2 = 1D - Math.Sin(MathHelper.Radians(angle.Value));
                        y2 = Math.Sin(MathHelper.Radians(angle.Value));
                    }
                    else if (angle <= 180)
                    {
                        y2 = Math.Sin(MathHelper.Radians(angle.Value));
                        x1 = 1D - Math.Sin(MathHelper.Radians(angle.Value));
                    }
                    else if (angle <= 270)
                    {
                        y1 = Math.Sin(MathHelper.Radians(angle.Value - 180));
                        x1 = 1D - Math.Sin(MathHelper.Radians(angle.Value - 180));
                    }
                    else
                    {
                        y1 = Math.Sin(MathHelper.Radians(angle.Value - 180));
                        x2 = 1D - Math.Sin(MathHelper.Radians(angle.Value - 180));
                    }

                    return $" x1=\"{(x1).ToString("0.00%", CultureInfo.InvariantCulture)}\" x2=\"{(x2).ToString("0.00%", CultureInfo.InvariantCulture)}\" y1=\"{y1.ToString("0.00%", CultureInfo.InvariantCulture)}\" y2=\"{y2.ToString("0.00%", CultureInfo.InvariantCulture)}\"";
            }
            return "";
        }

        private string GetOpacity(double opacity)
        {
            if (opacity > 0 && opacity < 1)
            {
                return $"stop-opacity=\"{opacity.ToString("0")}%\"";
            }
            return "";
        }

        private string SetStretchTileProps(RenderBlipFill blipFill)
        {
            if (blipFill.Stretch)
            {
                var x = Bounds.Width * blipFill.StretchOffset.LeftOffset / 100;
                var y = Bounds.Height * blipFill.StretchOffset.TopOffset / 100;
                var width = Bounds.Width - x - Bounds.Width * blipFill.StretchOffset.RightOffset / 100;
                var height = Bounds.Height - x - Bounds.Height * blipFill.StretchOffset.BottomOffset / 100;
                return $" preserveAspectRatio=\"none\" x=\"{SvgNumberFormat.ToSvgNumber(x)}\" y=\"{SvgNumberFormat.ToSvgNumber(y)}\" width=\"{width.ToSvgPixels()}\" height=\"{height.ToSvgPixels()}\" ";
            }
            else if (!(blipFill.Tile.HorizontalOffset == 0 && blipFill.Tile.VerticalOffset == 0 &&
                    blipFill.Tile.HorizontalRatio == 100 && blipFill.Tile.VerticalRatio == 100 && blipFill.Tile.FlipMode == TileFlipMode.None))
            {
                var flip = "";
                switch (blipFill.Tile.FlipMode)
                {
                    case TileFlipMode.X:
                        flip = $" transform=\"translate({SvgNumberFormat.ToSvgNumber(Bounds.Width)}, 0) scale(-1, 1)\"";
                        break;
                    case TileFlipMode.Y:
                        flip = $" transform=\"translate(0, {SvgNumberFormat.ToSvgNumber(Bounds.Height)}) scale(1, -1)\"";
                        break;
                    case TileFlipMode.XY:
                        flip = $" transform=\"translate({SvgNumberFormat.ToSvgNumber(Bounds.Width)}, {SvgNumberFormat.ToSvgNumber(Bounds.Height)}) scale(-1, -1)\"";
                        break;
                }
                return $"{flip}";
            }

            return "";
        }

        private object GetImageAsHref(RenderBlipFill blipFill)
        {
            return $"data:{blipFill.ContentType};base64," + Convert.ToBase64String(blipFill.ImageBytes);
        }
    }
}
