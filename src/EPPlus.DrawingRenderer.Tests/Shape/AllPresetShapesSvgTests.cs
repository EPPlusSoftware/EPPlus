/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  21/12/2026         EPPlus Software AB           Svg output validation for tests
 *************************************************************************************************/
using OfficeOpenXml.Drawing;

namespace EPPlus.DrawingRenderer.Tests.Shape
{
    /// <summary>
    /// Renders every preset shape and validates the svg. These tests do not check how a shape looks,
    /// only that it renders: no exception, well-formed svg, finite coordinates in range, unique ids and resolvable references.
    /// </summary>
    [TestClass]
    public class AllPresetShapesSvgTests : SvgRenderTestBase
    {
        public static IEnumerable<object[]> ShapeStyles
        {
            get
            {
                // CustomShape is not a preset: its geometry comes from custGeom, so it is not rendered from a preset definition.
                return Enum.GetValues(typeof(eShapeStyle)).Cast<eShapeStyle>()
                    .Where(s => s != eShapeStyle.CustomShape)
                    .Distinct()
                    .Select(s => new object[] { s });
            }
        }

        [TestMethod]
        [DynamicData(nameof(ShapeStyles))]
        public void PresetShape_RendersValidSvg(eShapeStyle style)
        {
            using (var p = CreatePackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var shape = AddShape(ws, style);
                var svg = shape.ToSvg(DeterministicOptions);
                AssertValidSvg(svg, style.ToString());
            }
        }

        [TestMethod]
        [DynamicData(nameof(ShapeStyles))]
        public void PresetShape_WithGradientShadowAndGlow_RendersValidSvg(eShapeStyle style)
        {
            using (var p = CreatePackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var shape = AddShape(ws, style);
                ApplyRichStyle(shape);
                var svg = shape.ToSvg(DeterministicOptions);
                var doc = AssertValidSvg(svg, style.ToString());
                if (HasFilledPath(style))
                {
                    Assert.IsTrue(SvgAssert.Elements(doc, "linearGradient").Any() || SvgAssert.Elements(doc, "radialGradient").Any(),
                        $"[{style}] The gradient fill is not written as a gradient.");
                }
            }
        }

        /// <summary>
        /// Lines, connectors and arcs are only stroked, so a fill is not written for them.
        /// </summary>
        private static bool HasFilledPath(eShapeStyle style)
        {
            var name = style.ToString();
            return name != "Line" && name != "LineInv" && name != "Arc" && name.IndexOf("Connector", StringComparison.Ordinal) < 0;
        }

        [TestMethod]
        [DynamicData(nameof(ShapeStyles))]
        public void PresetShape_WithoutExpandToContent_ViewBoxIsDrawingSize(eShapeStyle style)
        {
            using (var p = CreatePackage())
            {
                var ws = p.Workbook.Worksheets.Add("Sheet1");
                var shape = AddShape(ws, style);
                ApplyRichStyle(shape);
                var svg = shape.ToSvg(o => { DeterministicOptions(o); o.ExpandToContent = false; });
                var doc = AssertValidSvg(svg, style.ToString());
                Assert.AreEqual("240", (string?)doc.Root!.Attribute("width"), $"[{style}] svg width");
                Assert.AreEqual("160", (string?)doc.Root!.Attribute("height"), $"[{style}] svg height");
                var viewBox = SvgAssert.GetViewBox(doc, style.ToString());
                // The drawing is 240 x 160 pixels. Without ExpandToContent nothing widens the svg for overflow.
                Assert.AreEqual(0d, viewBox.X, 1d, $"[{style}] viewBox x");
                Assert.AreEqual(0d, viewBox.Y, 1d, $"[{style}] viewBox y");
                Assert.AreEqual(240d, viewBox.Width, 2d, $"[{style}] viewBox width");
                Assert.AreEqual(160d, viewBox.Height, 2d, $"[{style}] viewBox height");
            }
        }
    }
}
