using EPPlus.DrawingRenderer.RenderItems;
using EPPlus.DrawingRenderer.RenderItems.SvgItem;
using EPPlus.DrawingRenderer.RenderItems.Textbox;
using EPPlus.DrawingRenderer.Svg;
using EPPlus.Fonts.OpenType.Integration.DataHolders;
using EPPlus.Graphics;
using System.Text;

namespace EPPlus.DrawingRenderer.Tests.Chart.ClaudeTextContainer
{
    /// <summary>
    /// Tests for the cases where reusing the margin fill as the text box background (Rectangle)
    /// and rotating data labels with InnerRotation could break without failing to compile:
    /// - the background must stay below the text, also after the Middle anchor has laid the box out many times
    /// - callers read the title Rectangle's local Bottom/Right, so it must start at 0,0
    /// - the helper fill is invisible (opacity 0), so the first read must give it a normal style
    /// - the fill, the rotation centre and the rotated size must all use BoxWidth/BoxHeight
    /// - InnerRotation must turn the background with the text, around the box centre
    /// Only the bundled test fonts are used, so the tests do not depend on installed fonts.
    /// </summary>
    [TestClass]
    public class TextContainerBackgroundAndRotationTests : FontTestBase
    {
        const double Delta = 0.0001;

        #region Helpers
        private static GroupRenderItem CreateParent()
        {
            var bounds = new BoundingBox(0, 0, 500, 500);
            var parent = new GroupRenderItem(bounds);
            parent.Width = 500;
            parent.Height = 500;
            return parent;
        }

        private static TextContainer CreateTextBox(GroupRenderItem parent, string text = "Hello world")
        {
            var container = new TextContainer(parent, TestFolderContext);
            container.TextBody = new SvgTextBodyRenderItem(TestFolderContext, parent, true);
            container.TextBody.AddParagraph(new RichTextFormatSimple(text, "Roboto", 11f));
            container.LeftMargin = 3;
            container.TopMargin = 1.5;
            container.RightMargin = 4;
            container.BottomMargin = 2.5;
            Assert.IsTrue(container.BoxWidth - container.BoxHeight > 5, "Precondition: the box must be clearly wider than it is high.");
            return container;
        }

        private static BoundingBox GetRotationGroup(TextContainer container)
        {
            var rotationGroup = (BoundingBox)container.TextBody.Parent.Parent;
            Assert.AreEqual("Rotation", rotationGroup.Name, "Precondition: the margin group's parent is the rotation group.");
            return rotationGroup;
        }

        private static Transform GetMarginGroup(TextContainer container)
        {
            var marginGroup = container.TextBody.Parent;
            Assert.AreEqual("MarginGroup", marginGroup.Name, "Precondition: the text body's parent is the margin group.");
            return marginGroup;
        }

        private static string RenderSvg(BoundingBox bounds, params Transform[] items)
        {
            var sb = new StringBuilder();
            var renderer = new SvgShapeRenderer(bounds, sb, new SvgRenderOptions());
            renderer.Render(items.ToList());
            return sb.ToString();
        }

        /// <summary>
        /// Reads the overridden Width/Height a few times. Each read lays the box out again (CalculateMargin).
        /// </summary>
        private static void LayOutRepeatedly(TextContainer container)
        {
            for (int i = 0; i < 3; i++)
            {
                _ = container.Width;
                _ = container.Height;
            }
        }
        #endregion

        #region Drawing order
        [TestMethod]
        public void Rectangle_StaysBelowText_AfterMiddleAnchorLayout()
        {
            //The old Middle branch moved the fill to a temporary parent and back. Setting Parent re-adds an item
            //as the last child, which would put the background on top of the text.
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var rect = container.Rectangle;
            var rotationGroup = GetRotationGroup(container);
            var marginGroup = GetMarginGroup(container);

            container.SetRotationAnchorInner(RotationAnchor.Middle);
            container.InnerRotation = 45;
            LayOutRepeatedly(container);

            Assert.AreSame(rotationGroup, rect.Parent, "The background must not change parent during layout.");
            Assert.AreEqual(1, rotationGroup.ChildObjects.Count(c => ReferenceEquals(c, rect)), "The background must not be added twice.");
            Assert.IsTrue(rotationGroup.ChildObjects.IndexOf(rect) < rotationGroup.ChildObjects.IndexOf(marginGroup),
                "The background must come before the margin group (the text), so it is drawn below it.");
        }

        [TestMethod]
        public void Svg_RotatedBackground_IsDrawnBeforeText()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Rectangle.Style.FillColor = "#F9F6C4";
            container.SetRotationAnchorInner(RotationAnchor.Middle);
            container.InnerRotation = -45;
            LayOutRepeatedly(container);
            container.PrepareForRender();

            var svg = RenderSvg(parent, parent);

            var rotIx = svg.IndexOf("rotate(-45, ", StringComparison.Ordinal);
            var rectIx = svg.IndexOf("data-name=\"Textbox_BG\"", StringComparison.Ordinal);
            var textIx = svg.IndexOf("<text", StringComparison.Ordinal);
            Assert.IsTrue(rotIx >= 0, "The rotation group was not rotated. SVG: " + svg);
            Assert.IsTrue(rectIx > rotIx, "The background must be inside the rotated group, so it turns with the text. SVG: " + svg);
            Assert.IsTrue(textIx > rectIx, "The background must come before the text. SVG: " + svg);
        }
        #endregion

        #region Local coordinates (read by the chart layout)
        [TestMethod]
        public void Rectangle_LocalBounds_StartAtZero_WithMarginsAndOffsetContainer()
        {
            //ChartRenderer and DrawingChart read Title.Rectangle.Bottom/Right, which are local values.
            //With the old rectangle they were BoxHeight/BoxWidth, so they must stay that.
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Left = 100;
            container.Top = 40;

            var rect = container.Rectangle;
            LayOutRepeatedly(container);

            Assert.AreEqual(0d, rect.Left, Delta);
            Assert.AreEqual(0d, rect.Top, Delta);
            Assert.AreEqual(container.BoxWidth, rect.Right, Delta);
            Assert.AreEqual(container.BoxHeight, rect.Bottom, Delta);
        }

        [TestMethod]
        public void Rectangle_GlobalPosition_IsContainerPosition()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Left = 100;
            container.Top = 40;

            var rect = container.Rectangle;

            Assert.AreEqual(container.Position.X, rect.GlobalLeft, Delta, "The margins must not move the background.");
            Assert.AreEqual(container.Position.Y, rect.GlobalTop, Delta, "The margins must not move the background.");
        }

        [TestMethod]
        public void PrepareForRender_DoesNotMoveRectangle()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Left = 100;
            container.Top = 40;
            var globalLeft = container.Rectangle.GlobalLeft;
            var globalTop = container.Rectangle.GlobalTop;

            container.PrepareForRender();

            Assert.AreEqual(globalLeft, container.Rectangle.GlobalLeft, Delta);
            Assert.AreEqual(globalTop, container.Rectangle.GlobalTop, Delta);
        }
        #endregion

        #region Style of the reused helper fill
        [TestMethod]
        public void Rectangle_FirstRead_ReplacesInvisibleHelperStyle()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var helper = (RectRenderItem)GetRotationGroup(container).ChildObjects[0];
            Assert.AreEqual(0d, helper.Style.FillOpacity, "Precondition: the helper fill is invisible before Rectangle is read.");
            Assert.AreNotEqual("Textbox_BG", helper.Name, "Precondition: the helper fill is not named Textbox_BG before Rectangle is read.");

            var rect = container.Rectangle;
            var defaults = new RenderItemStyle();

            Assert.AreSame(helper, rect);
            Assert.AreEqual("Textbox_BG", rect.Name);
            Assert.AreEqual(defaults.FillOpacity, rect.Style.FillOpacity,
                "A fill that does not set the opacity (pattern, picture) would stay invisible.");
            Assert.AreEqual(defaults.FillColor, rect.Style.FillColor);
        }

        [TestMethod]
        public void Rectangle_LaterReads_KeepTheCallersStyle()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Rectangle.Style.FillColor = "#123456";
            container.Rectangle.Style.FillOpacity = 0.5;

            LayOutRepeatedly(container);
            container.PrepareForRender();

            Assert.AreEqual("#123456", container.Rectangle.Style.FillColor);
            Assert.AreEqual(0.5, container.Rectangle.Style.FillOpacity);
        }

        [TestMethod]
        public void Svg_UnusedHelperFill_IsNotRenderedAsBackground()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.SetRotationAnchorInner(RotationAnchor.Middle);
            container.InnerRotation = 30;
            LayOutRepeatedly(container);

            var svg = RenderSvg(parent, parent);

            Assert.IsFalse(svg.Contains("data-name=\"Textbox_BG\""), "A container that never read Rectangle must not get a background. SVG: " + svg);
        }
        #endregion

        #region Live values: changes made straight to the text body, with no layout call in between
        //The text body does not tell the container when it changes, so nothing here calls Width/Height,
        //AddText, a margin setter or anything else that runs CalculateMargin. The values must still be right.

        private static TextContainer CreateFixedWidthTextBox(GroupRenderItem parent)
        {
            var container = CreateTextBox(parent);
            container.TextBody.AutoSize = false;
            return container;
        }

        [TestMethod]
        public void Live_RectangleSize_FollowsTextBodyWidth()
        {
            var parent = CreateParent();
            var container = CreateFixedWidthTextBox(parent);
            var rect = container.Rectangle;

            container.TextBody.Width = 200;

            Assert.AreEqual(3 + 200 + 4, rect.Width, Delta);
            Assert.AreEqual(container.BoxWidth, rect.Width, Delta);
        }

        [TestMethod]
        public void Live_RectangleSize_FollowsTextBodyOffset()
        {
            //As the trendline label does: AddParagraph, then TextBody.Top.
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var rect = container.Rectangle;
            var height = rect.Height;

            container.TextBody.Top = 10;

            Assert.AreEqual(height + 10, rect.Height, Delta);
            Assert.AreEqual(container.BoxHeight, rect.Height, Delta);
        }

        [TestMethod]
        public void Live_RectangleSize_FollowsAddedParagraph()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var rect = container.Rectangle;
            var height = rect.Height;

            container.TextBody.AddParagraph(new RichTextFormatSimple("Second line", "Roboto", 11f));
            container.TextBody.RecalculateParagraphs(true);

            Assert.IsTrue(rect.Height > height, "Precondition: a second paragraph makes the box higher.");
            Assert.AreEqual(container.BoxHeight, rect.Height, Delta);
        }

        [TestMethod]
        public void Live_RotationPoint_FollowsTextBodyWidth()
        {
            var parent = CreateParent();
            var container = CreateFixedWidthTextBox(parent);
            container.SetRotationAnchorInner(RotationAnchor.Middle);
            container.InnerRotation = 45;
            var rotationGroup = GetRotationGroup(container);

            container.TextBody.Width = 200;

            Assert.AreEqual((3 + 200 + 4) / 2d, rotationGroup.RotationPoint.Left, Delta);
            Assert.AreEqual(container.BoxCenter.X, rotationGroup.RotationPoint.Left, Delta);
            Assert.AreEqual(container.BoxCenter.Y, rotationGroup.RotationPoint.Top, Delta);
        }

        [TestMethod]
        public void Live_RotationPoint_FollowsAnchor()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var rotationGroup = GetRotationGroup(container);
            var defaultPoint = rotationGroup.RotationPoint;

            container.SetRotationAnchorInner(RotationAnchor.Middle);
            Assert.AreEqual(container.BoxCenter.X, rotationGroup.RotationPoint.Left, Delta);

            container.SetRotationAnchorInner(RotationAnchor.TopLeft);
            Assert.AreSame(defaultPoint, rotationGroup.RotationPoint, "TopLeft must give the default rotation point back.");
        }

        [TestMethod]
        public void Live_Svg_UsesCurrentRotationPoint()
        {
            //The rotation point written to the SVG must be the centre of the box as it is when rendered,
            //not as it was when the rotation was set.
            var parent = CreateParent();
            var container = CreateFixedWidthTextBox(parent);
            container.SetRotationAnchorInner(RotationAnchor.Middle);
            container.InnerRotation = 45;
            var svgBefore = RenderSvg(parent, parent);

            container.TextBody.Width = 300;
            var svgAfter = RenderSvg(parent, parent);

            var before = GetRotateArguments(svgBefore, "rotate(45, ");
            var after = GetRotateArguments(svgAfter, "rotate(45, ");
            Assert.AreNotEqual(before, after, "The SVG rotation point did not follow the new box width. SVG: " + svgAfter);
        }

        private static string GetRotateArguments(string svg, string rotate)
        {
            var ix = svg.IndexOf(rotate, StringComparison.Ordinal);
            Assert.IsTrue(ix >= 0, $"'{rotate}' was not found. SVG: " + svg);
            var end = svg.IndexOf(')', ix);
            return svg.Substring(ix, end - ix);
        }

        [TestMethod]
        public void Live_RotatedBoxSize_FollowsTextBodyWidth()
        {
            var parent = CreateParent();
            var container = CreateFixedWidthTextBox(parent);
            container.Rotation = -90;

            container.TextBody.Width = 200;

            Assert.AreEqual(3 + 200 + 4, container.GetRotatedBoxHeight(), 0.001);
            Assert.AreEqual(container.BoxHeight, container.GetRotatedBoxWidth(), 0.001);
        }

        [TestMethod]
        public void Live_MarginGroupSize_IsTextBodyPlusRightAndBottomMargins()
        {
            var parent = CreateParent();
            var container = CreateFixedWidthTextBox(parent);
            var marginGroup = GetMarginGroup(container);

            container.TextBody.Width = 200;
            container.RightMargin = 6;

            Assert.AreEqual(200 + 6, marginGroup.Size.X, Delta);
            Assert.AreEqual(container.TextBody.Height + container.BottomMargin, marginGroup.Size.Y, Delta);
        }

        [TestMethod]
        public void Live_RectangleSize_IgnoresDirectWrites()
        {
            //DrawingChart and ChartRenderer write Title.Rectangle.Width/Height. The size must still be the box.
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var rect = container.Rectangle;

            rect.Width = 999;
            rect.Height = 999;

            Assert.AreEqual(container.BoxWidth, rect.Width, Delta);
            Assert.AreEqual(container.BoxHeight, rect.Height, Delta);
        }

        [TestMethod]
        public void Live_ContainerWidth_FollowsTextBodyWidth()
        {
            //The overridden Width/Height (rotated bounds) must follow too.
            var parent = CreateParent();
            var container = CreateFixedWidthTextBox(parent);

            container.TextBody.Width = 200;

            Assert.AreEqual(3 + 200 + 4, container.Width, 0.001);
        }
        #endregion

        #region One box geometry
        [TestMethod]
        public void Rectangle_IncludesTextBodyOffset_AfterLayout()
        {
            //The trendline label moves its text body down (TextBody.Top). The background must still cover it.
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var rect = container.Rectangle;

            container.TextBody.Top = 10;
            container.TextBody.Left = 5;
            LayOutRepeatedly(container);

            Assert.AreEqual(container.BoxWidth, rect.Width, Delta);
            Assert.AreEqual(container.BoxHeight, rect.Height, Delta);
        }

        [TestMethod]
        public void MiddleAnchor_RotationPoint_IncludesTextBodyOffset()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.TextBody.Top = 10;
            container.TextBody.Left = 5;

            container.SetRotationAnchorInner(RotationAnchor.Middle);
            var rotationGroup = GetRotationGroup(container);

            Assert.AreEqual(container.BoxWidth / 2, rotationGroup.RotationPoint.Left, Delta);
            Assert.AreEqual(container.BoxHeight / 2, rotationGroup.RotationPoint.Top, Delta);
        }

        [TestMethod]
        public void MiddleAnchor_RotationPoint_FollowsMarginChanges()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.SetRotationAnchorInner(RotationAnchor.Middle);
            container.InnerRotation = 45;

            container.LeftMargin = 10;
            container.RightMargin = 20;
            container.TopMargin = 6;
            container.BottomMargin = 8;
            var rotationGroup = GetRotationGroup(container);

            Assert.AreEqual(container.BoxCenter.X, rotationGroup.RotationPoint.Left, Delta);
            Assert.AreEqual(container.BoxCenter.Y, rotationGroup.RotationPoint.Top, Delta);
        }

        [TestMethod]
        public void TopLeftAnchor_ClearsRotationPoint_AfterMiddle()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var rotationGroup = GetRotationGroup(container);
            var defaultPoint = rotationGroup.RotationPoint;

            container.SetRotationAnchorInner(RotationAnchor.Middle);
            container.SetRotationAnchorInner(RotationAnchor.TopLeft);

            Assert.AreEqual(defaultPoint.Left, rotationGroup.RotationPoint.Left, Delta);
            Assert.AreEqual(defaultPoint.Top, rotationGroup.RotationPoint.Top, Delta);
        }
        #endregion

        #region InnerRotation turns text and background together
        [TestMethod]
        [DataRow(45d)]
        [DataRow(-45d)]
        [DataRow(90d)]
        [DataRow(-90d)]
        public void InnerRotation_TurnsRectangle_ToTheRotatedBoxSize(double rotation)
        {
            //Only the size is checked: Transform.GetWorldMatrix ignores RotationPoint, so the object model turns
            //around the item's own origin. The pivot is only applied in the SVG output (see the SVG tests).
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Left = 100;
            container.Top = 40;
            var rect = container.Rectangle;

            container.SetRotationAnchorInner(RotationAnchor.Middle);
            container.InnerRotation = rotation;

            var rotated = rect.GetGlobalBoundingbox();
            Assert.AreEqual(container.GetRotatedBoxWidth(), rotated.Width, 0.001);
            Assert.AreEqual(container.GetRotatedBoxHeight(), rotated.Height, 0.001);
        }

        [TestMethod]
        public void InnerRotation_TurnsTextAndRectangleInTheSameGroup()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var rect = container.Rectangle;
            var rotationGroup = GetRotationGroup(container);

            container.SetRotationAnchorInner(RotationAnchor.Middle);
            container.InnerRotation = 90;

            Assert.AreSame(rotationGroup, rect.Parent, "The background must be in the turned group.");
            Assert.AreSame(rotationGroup, GetMarginGroup(container).Parent, "The text must be in the same turned group.");
            Assert.AreEqual(90d, rotationGroup.LocalRotation, Delta);
        }

        [TestMethod]
        public void RotatedBoxSize_IncludesInnerRotation()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);

            container.SetRotationAnchorInner(RotationAnchor.Middle);
            container.InnerRotation = -90;

            Assert.AreEqual(container.BoxHeight, container.GetRotatedBoxWidth(), Delta);
            Assert.AreEqual(container.BoxWidth, container.GetRotatedBoxHeight(), Delta);
        }

        [TestMethod]
        public void InnerRotation_DoesNotRotateTheContainer()
        {
            //Only the rotation group turns. A rotated container as well would turn the label twice.
            var parent = CreateParent();
            var container = CreateTextBox(parent);

            container.SetRotationAnchorInner(RotationAnchor.Middle);
            container.InnerRotation = 45;

            Assert.AreEqual(0d, container.Rotation, Delta);
            Assert.AreEqual(45d, container.InnerRotation, Delta);
        }

        [TestMethod]
        public void OuterRotation_StillTurnsRectangle()
        {
            //Titles turn the whole container with Rotation. The background must turn with it.
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var rect = container.Rectangle;

            container.Rotation = -90;

            var bounds = rect.GetGlobalBoundingbox();
            Assert.AreEqual(container.BoxHeight, bounds.Width, 0.001);
            Assert.AreEqual(container.BoxWidth, bounds.Height, 0.001);
        }
        #endregion
    }
}
