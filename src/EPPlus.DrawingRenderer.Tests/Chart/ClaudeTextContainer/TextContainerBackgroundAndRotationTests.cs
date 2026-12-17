using System.Linq;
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

        /// <summary>
        /// The rotation group: placed at the rotation point, it holds InnerRotation.
        /// </summary>
        private static BoundingBox GetRotationGroup(TextContainer container)
        {
            var rotationGroup = (BoundingBox)GetBoxGroup(container).Parent;
            Assert.AreEqual("Rotation", rotationGroup.Name, "Precondition: the box group's parent is the rotation group.");
            return rotationGroup;
        }

        /// <summary>
        /// The group that holds the background and the margin group, moved back from the rotation point.
        /// </summary>
        private static BoundingBox GetBoxGroup(TextContainer container)
        {
            var boxGroup = (BoundingBox)container.TextBody.Parent.Parent;
            Assert.AreEqual("RotationOffset", boxGroup.Name, "Precondition: the margin group's parent is the rotation offset group.");
            return boxGroup;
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
        /// Reads the overridden Width/Height a few times. None of the reads may change the layout.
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
            var boxGroup = GetBoxGroup(container);
            var marginGroup = GetMarginGroup(container);

            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = 45;
            LayOutRepeatedly(container);

            Assert.AreSame(boxGroup, rect.Parent, "The background must not change parent during layout.");
            Assert.AreEqual(1, boxGroup.ChildObjects.Count(c => ReferenceEquals(c, rect)), "The background must not be added twice.");
            Assert.IsTrue(boxGroup.ChildObjects.IndexOf(rect) < boxGroup.ChildObjects.IndexOf(marginGroup),
                "The background must come before the margin group (the text), so it is drawn below it.");
        }

        [TestMethod]
        public void Svg_RotatedBackground_IsDrawnBeforeText()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.HasBackground = true;
            container.Rectangle.Style.FillColor = "#F9F6C4";
            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = -45;
            LayOutRepeatedly(container);

            var svg = RenderSvg(parent, parent);

            var rotIx = svg.IndexOf("rotate(-45)", StringComparison.Ordinal);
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
        #endregion

        #region Style of the reused helper fill
        [TestMethod]
        public void Rectangle_Read_ChangesNothing()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);

            var rect = container.Rectangle;
            var width = rect.Width;

            Assert.IsFalse(container.HasBackground);
            Assert.AreEqual(0d, rect.Style.FillOpacity, "Reading the rectangle, e.g. for its size, must keep the helper fill invisible.");
            Assert.AreEqual("MarginGroupFill", rect.Name);
        }

        [TestMethod]
        public void HasBackground_ReplacesInvisibleHelperStyle()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var helper = (RectRenderItem)GetBoxGroup(container).ChildObjects[0];
            Assert.AreEqual(0d, helper.Style.FillOpacity, "Precondition: the helper fill is invisible before the background is switched on.");
            Assert.AreNotEqual("Textbox_BG", helper.Name, "Precondition: the helper fill is not named Textbox_BG before the background is switched on.");

            container.HasBackground = true;
            var rect = container.Rectangle;
            var defaults = new RenderItemStyle();

            Assert.AreSame(helper, rect);
            Assert.AreEqual("Textbox_BG", rect.Name);
            Assert.AreEqual(defaults.FillOpacity, rect.Style.FillOpacity,
                "A fill that does not set the opacity (pattern, picture) would stay invisible.");
            Assert.AreEqual(defaults.FillColor, rect.Style.FillColor);
        }

        [TestMethod]
        public void HasBackground_SetAfterStyling_KeepsTheStyle()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Rectangle.Style.FillColor = "#ff0000";
            container.Rectangle.Style.FillOpacity = 0.5;

            container.HasBackground = true;

            Assert.AreEqual("Textbox_BG", container.Rectangle.Name);
            Assert.AreEqual("#ff0000", container.Rectangle.Style.FillColor);
            Assert.AreEqual(0.5, container.Rectangle.Style.FillOpacity);
        }

        [TestMethod]
        public void HasBackground_SetAfterAColourOnly_KeepsTheColour_AndMakesItVisible()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Rectangle.Style.FillColor = "#00ff00";

            container.HasBackground = true;

            Assert.AreEqual("#00ff00", container.Rectangle.Style.FillColor);
            Assert.AreEqual(new RenderItemStyle().FillOpacity, container.Rectangle.Style.FillOpacity,
                "The helper's opacity 0 would hide the colour.");
        }

        [TestMethod]
        public void Rectangle_LaterReads_KeepTheCallersStyle()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.HasBackground = true;
            container.Rectangle.Style.FillColor = "#123456";
            container.Rectangle.Style.FillOpacity = 0.5;

            LayOutRepeatedly(container);
            container.HasBackground = true;

            Assert.AreEqual("#123456", container.Rectangle.Style.FillColor, "Setting HasBackground to true again must keep the style.");
            Assert.AreEqual(0.5, container.Rectangle.Style.FillOpacity);
        }

        [TestMethod]
        public void HasBackground_False_RestoresTheInvisibleHelper()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.HasBackground = true;
            container.Rectangle.Style.FillColor = "#123456";

            container.HasBackground = false;

            Assert.AreEqual(0d, container.Rectangle.Style.FillOpacity);
            Assert.AreEqual("MarginGroupFill", container.Rectangle.Name);
            var svg = RenderSvg(parent, parent);
            Assert.AreEqual(-1, svg.IndexOf("Textbox_BG", StringComparison.Ordinal));
        }

        [TestMethod]
        public void Svg_UnusedHelperFill_IsNotRenderedAsBackground()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.InnerRotationAnchor = RotationAnchor.Middle;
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
            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = 45;
            var rotationGroup = GetRotationGroup(container);

            container.TextBody.Width = 200;

            Assert.AreEqual((3 + 200 + 4) / 2d, rotationGroup.LocalPosition.X, Delta);
            Assert.AreEqual(container.BoxCenter.X, rotationGroup.LocalPosition.X, Delta);
            Assert.AreEqual(container.BoxCenter.Y, rotationGroup.LocalPosition.Y, Delta);
        }

        [TestMethod]
        public void Live_RotationPoint_FollowsAnchor()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var rotationGroup = GetRotationGroup(container);

            container.InnerRotationAnchor = RotationAnchor.Middle;
            Assert.AreEqual(container.BoxCenter.X, rotationGroup.LocalPosition.X, Delta);

            container.InnerRotationAnchor = RotationAnchor.TopLeft;
            Assert.AreEqual(0d, rotationGroup.LocalPosition.X, Delta, "TopLeft must put the rotation point back at the box start.");
            Assert.AreEqual(0d, rotationGroup.LocalPosition.Y, Delta, "TopLeft must put the rotation point back at the box start.");
        }

        [TestMethod]
        public void Live_Svg_UsesCurrentRotationPoint()
        {
            //The rotation point written to the SVG must be the centre of the box as it is when rendered,
            //not as it was when the rotation was set.
            var parent = CreateParent();
            var container = CreateFixedWidthTextBox(parent);
            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = 45;
            var svgBefore = RenderSvg(parent, parent);

            container.TextBody.Width = 300;
            var svgAfter = RenderSvg(parent, parent);

            var before = TextContainerSvgRotation.GetSingle(svgBefore);
            var after = TextContainerSvgRotation.GetSingle(svgAfter);
            Assert.AreEqual(45d, after.Angle, Delta);
            Assert.AreNotEqual(before.PivotX, after.PivotX, 0.5, "The SVG rotation point did not follow the new box width. SVG: " + svgAfter);
            Assert.AreEqual(TextContainerSvgRotation.ToPixels(container.BoxCenter.X), after.PivotX, 0.01);
            Assert.AreEqual(-after.PivotX, after.OffsetX, 0.01);
        }

        [TestMethod]
        public void Live_RotatedBoxSize_FollowsTextBodyWidth()
        {
            var parent = CreateParent();
            var container = CreateFixedWidthTextBox(parent);
            container.Rotation = -90;

            container.TextBody.Width = 200;

            Assert.AreEqual(3 + 200 + 4, container.RotatedHeight, 0.001);
            Assert.AreEqual(container.BoxHeight, container.RotatedWidth, 0.001);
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
            //The overridden Width/Height (rotated bounds) and the live Size must follow too.
            var parent = CreateParent();
            var container = CreateFixedWidthTextBox(parent);

            container.TextBody.Width = 200;

            Assert.AreEqual(3 + 200 + 4, container.Width, 0.001);
            Assert.AreEqual(3 + 200 + 4, container.Size.X, 0.001);
        }

        [TestMethod]
        public void Live_ContainerSize_IsTheBox_AndFollowsItsChanges()
        {
            //The size used to be stored by a preparation call, so it was 0 before it and stale after any later change.
            var parent = CreateParent();
            var container = CreateFixedWidthTextBox(parent);

            Assert.AreEqual(container.BoxWidth, container.Size.X, 0.001);
            Assert.AreEqual(container.BoxHeight, container.Size.Y, 0.001);

            container.TextBody.Width = 150;

            Assert.AreEqual(container.BoxWidth, container.Size.X, 0.001, "Size must follow the text body.");
            Assert.AreEqual(container.BoxHeight, container.Size.Y, 0.001);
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

            container.InnerRotationAnchor = RotationAnchor.Middle;
            var rotationGroup = GetRotationGroup(container);

            Assert.AreEqual(container.BoxWidth / 2, rotationGroup.LocalPosition.X, Delta);
            Assert.AreEqual(container.BoxHeight / 2, rotationGroup.LocalPosition.Y, Delta);
        }

        [TestMethod]
        public void MiddleAnchor_RotationPoint_FollowsMarginChanges()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = 45;

            container.LeftMargin = 10;
            container.RightMargin = 20;
            container.TopMargin = 6;
            container.BottomMargin = 8;
            var rotationGroup = GetRotationGroup(container);

            Assert.AreEqual(container.BoxCenter.X, rotationGroup.LocalPosition.X, Delta);
            Assert.AreEqual(container.BoxCenter.Y, rotationGroup.LocalPosition.Y, Delta);
        }

        [TestMethod]
        public void TopLeftAnchor_ClearsRotationPoint_AfterMiddle()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var rotationGroup = GetRotationGroup(container);
            var boxGroup = GetBoxGroup(container);

            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotationAnchor = RotationAnchor.TopLeft;

            Assert.AreEqual(0d, rotationGroup.LocalPosition.X, Delta);
            Assert.AreEqual(0d, rotationGroup.LocalPosition.Y, Delta);
            Assert.AreEqual(0d, boxGroup.LocalPosition.X, Delta);
            Assert.AreEqual(0d, boxGroup.LocalPosition.Y, Delta);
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
            //The size of the turned box. Where it turns around is checked by the Pivot_* tests.
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Left = 100;
            container.Top = 40;
            var rect = container.Rectangle;

            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = rotation;

            var rotated = rect.GetGlobalBoundingbox();
            Assert.AreEqual(container.RotatedWidth, rotated.Width, 0.001);
            Assert.AreEqual(container.RotatedHeight, rotated.Height, 0.001);
        }

        [TestMethod]
        public void InnerRotation_TurnsTextAndRectangleInTheSameGroup()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var rect = container.Rectangle;
            var rotationGroup = GetRotationGroup(container);
            var boxGroup = GetBoxGroup(container);

            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = 90;

            Assert.AreSame(boxGroup, rect.Parent, "The background must be in the turned group.");
            Assert.AreSame(boxGroup, GetMarginGroup(container).Parent, "The text must be in the same turned group.");
            Assert.AreSame(rotationGroup, boxGroup.Parent);
            Assert.AreEqual(90d, rotationGroup.LocalRotation, Delta);
            Assert.AreEqual(0d, boxGroup.LocalRotation, Delta, "Only the rotation group turns.");
        }

        [TestMethod]
        public void RotatedBoxSize_IncludesInnerRotation()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);

            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = -90;

            Assert.AreEqual(container.BoxHeight, container.RotatedWidth, Delta);
            Assert.AreEqual(container.BoxWidth, container.RotatedHeight, Delta);
        }

        [TestMethod]
        public void InnerRotation_DoesNotRotateTheContainer()
        {
            //Only the rotation group turns. A rotated container as well would turn the label twice.
            var parent = CreateParent();
            var container = CreateTextBox(parent);

            container.InnerRotationAnchor = RotationAnchor.Middle;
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

        #region Step 2: the rotation point is a parent Transform
        //A Transform turns around its own origin. The text box turns around its rotation point because the
        //rotation group is placed at that point and the box group under it is moved back by the same amount.

        [TestMethod]
        public void Pivot_MiddleAnchor_RotationGroupIsOnTheBoxCentre()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);

            container.InnerRotationAnchor = RotationAnchor.Middle;

            var rotationGroup = GetRotationGroup(container);
            var boxGroup = GetBoxGroup(container);
            Assert.AreEqual(container.BoxCenter.X, rotationGroup.LocalPosition.X, Delta);
            Assert.AreEqual(container.BoxCenter.Y, rotationGroup.LocalPosition.Y, Delta);
            Assert.AreEqual(-container.BoxCenter.X, boxGroup.LocalPosition.X, Delta);
            Assert.AreEqual(-container.BoxCenter.Y, boxGroup.LocalPosition.Y, Delta);
        }

        [TestMethod]
        public void Pivot_Unrotated_BoxIsWhereItIsWithTheTopLeftAnchor()
        {
            var parent = CreateParent();
            var topLeft = CreateTextBox(parent);
            topLeft.Left = 100;
            topLeft.Top = 40;
            var middle = CreateTextBox(parent);
            middle.Left = 100;
            middle.Top = 40;

            middle.InnerRotationAnchor = RotationAnchor.Middle;

            Assert.AreEqual(topLeft.Rectangle.Position.X, middle.Rectangle.Position.X, Delta);
            Assert.AreEqual(topLeft.Rectangle.Position.Y, middle.Rectangle.Position.Y, Delta);
            Assert.AreEqual(topLeft.TextBody.Position.X, middle.TextBody.Position.X, Delta);
            Assert.AreEqual(topLeft.TextBody.Position.Y, middle.TextBody.Position.Y, Delta);
        }

        [TestMethod]
        public void Pivot_MiddleAnchor_BoxCentreStaysPutInTheModel()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Left = 100;
            container.Top = 40;
            container.InnerRotationAnchor = RotationAnchor.Middle;
            var boxGroup = GetBoxGroup(container);
            var centre = container.BoxCenter;
            var before = boxGroup.TransformPointToWorld(centre);

            container.InnerRotation = 60;

            var after = boxGroup.TransformPointToWorld(centre);
            Assert.AreEqual(before.X, after.X, Delta);
            Assert.AreEqual(before.Y, after.Y, Delta);
            Assert.AreEqual(GetRotationGroup(container).Position.X, after.X, Delta, "The rotation group is the rotation point.");
            Assert.AreEqual(GetRotationGroup(container).Position.Y, after.Y, Delta, "The rotation group is the rotation point.");
        }

        [TestMethod]
        public void Pivot_TopLeftAnchor_BoxStartStaysPutInTheModel()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Left = 100;
            container.Top = 40;
            var start = container.Rectangle.Position;

            container.InnerRotation = 60;

            Assert.AreEqual(start.X, container.Rectangle.Position.X, Delta);
            Assert.AreEqual(start.Y, container.Rectangle.Position.Y, Delta);
        }

        [TestMethod]
        [DataRow(RotationAnchor.TopLeft, 0d)]
        [DataRow(RotationAnchor.TopLeft, 60d)]
        [DataRow(RotationAnchor.TopLeft, -45d)]
        [DataRow(RotationAnchor.TopLeft, 180d)]
        [DataRow(RotationAnchor.Middle, 60d)]
        [DataRow(RotationAnchor.Middle, -135d)]
        public void TurnedBox_StartsAtContentOffset_AndIsTheSize(RotationAnchor anchor, double rotation)
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Left = 100;
            container.Top = 40;
            container.InnerRotationAnchor = anchor;

            container.InnerRotation = rotation;

            var turned = container.Rectangle.GetGlobalBoundingbox();
            Assert.AreEqual(container.GlobalLeft + container.ContentOffset.X, turned.Left, Delta);
            Assert.AreEqual(container.GlobalTop + container.ContentOffset.Y, turned.Top, Delta);
            Assert.AreEqual(turned.Width, container.Width, Delta);
            Assert.AreEqual(turned.Height, container.Height, Delta);
        }

        [TestMethod]
        [DataRow(RotationAnchor.TopLeft, 0d)]
        [DataRow(RotationAnchor.TopLeft, 60d)]
        [DataRow(RotationAnchor.Middle, -45d)]
        public void BoxCenterInParent_IsTheBoxCentre_InTheParentsCoordinates(RotationAnchor anchor, double rotation)
        {
            var parent = CreateParent();
            parent.Left = 30;
            parent.Rotation = 20;
            var container = CreateTextBox(parent);
            container.Left = 100;
            container.Top = 40;
            container.InnerRotationAnchor = anchor;
            container.InnerRotation = rotation;

            var centreInWorld = GetBoxGroup(container).TransformPointToWorld(container.BoxCenter);
            var expected = centreInWorld * parent.GetWorldMatrix().Inverse();

            Assert.AreEqual(expected.X, container.BoxCenterInParent.X, Delta);
            Assert.AreEqual(expected.Y, container.BoxCenterInParent.Y, Delta);
        }

        [TestMethod]
        public void BoxCenterInParent_DoesNotMove_WhenTurnedAroundTheMiddle()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Left = 100;
            container.Top = 40;
            container.InnerRotationAnchor = RotationAnchor.Middle;
            var before = container.BoxCenterInParent;

            container.InnerRotation = 75;

            Assert.AreEqual(before.X, container.BoxCenterInParent.X, Delta);
            Assert.AreEqual(before.Y, container.BoxCenterInParent.Y, Delta);
            Assert.AreEqual(100 + container.BoxWidth / 2, before.X, Delta);
            Assert.AreEqual(40 + container.BoxHeight / 2, before.Y, Delta);
        }

        [TestMethod]
        public void ContentOffset_IsZero_WhenNotTurned()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.InnerRotationAnchor = RotationAnchor.Middle;

            Assert.AreEqual(0, container.ContentOffset.X, Delta);
            Assert.AreEqual(0, container.ContentOffset.Y, Delta);
        }

        [TestMethod]
        public void ContentOffset_FollowsTheText()
        {
            var parent = CreateParent();
            var container = CreateFixedWidthTextBox(parent);
            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = 30;

            container.TextBody.Width = 150;

            var turned = container.Rectangle.GetGlobalBoundingbox();
            Assert.AreEqual(container.GlobalLeft + container.ContentOffset.X, turned.Left, Delta);
            Assert.AreEqual(container.GlobalTop + container.ContentOffset.Y, turned.Top, Delta);
            Assert.AreEqual(turned.Width, container.Width, Delta);
        }

        [TestMethod]
        public void Align_MovesTheTurnedBoxToTheOrigin_AndIsIdempotent()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Left = 100;
            container.Top = 40;
            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = 60;

            container.AlignLeftWithXPos();
            container.AlignTopWithYPos();
            container.AlignLeftWithXPos();
            container.AlignTopWithYPos();

            Assert.AreEqual(0, container.ContentOffset.X, Delta);
            Assert.AreEqual(0, container.ContentOffset.Y, Delta);
            var turned = container.Rectangle.GetGlobalBoundingbox();
            Assert.AreEqual(container.GlobalLeft, turned.Left, Delta);
            Assert.AreEqual(container.GlobalTop, turned.Top, Delta);
            Assert.AreEqual(turned.Right, container.GlobalRight, Delta, "Once aligned, GlobalRight is the turned box's right edge.");
            Assert.AreEqual(turned.Bottom, container.GlobalBottom, Delta);
        }

        [TestMethod]
        public void Pivot_RotationPointFollowsTheBoxWhileRotated()
        {
            var parent = CreateParent();
            var container = CreateFixedWidthTextBox(parent);
            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = 30;

            container.TextBody.Width = 150;

            var centreInWorld = GetBoxGroup(container).TransformPointToWorld(container.BoxCenter);
            Assert.AreEqual(GetRotationGroup(container).Position.X, centreInWorld.X, Delta);
            Assert.AreEqual(GetRotationGroup(container).Position.Y, centreInWorld.Y, Delta);
        }

        private static RectRenderItem GetBackgroundBounds(TextContainer container)
        {
            //bgFillRect: the first child of the inner group.
            var innerGroup = GetRotationGroup(container).Parent;
            Assert.AreEqual("innerGroup/Position adjust", innerGroup.Name, "Precondition: the rotation group's parent is the inner group.");
            return (RectRenderItem)innerGroup.ChildObjects[0];
        }

        [TestMethod]
        public void Live_BackgroundBounds_AreCentredOnTheBoxWithMiddleAnchor()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = -30;
            var bg = GetBackgroundBounds(container);
            var centre = container.BoxCenter;

            Assert.AreEqual(centre.X, bg.Left + bg.Width / 2d, Delta);
            Assert.AreEqual(centre.Y, bg.Top + bg.Height / 2d, Delta);
        }

        [TestMethod]
        public void Live_BackgroundBounds_FollowRotationWithoutLayoutCall()
        {
            //Nothing reads Width/Height or sets a margin between the rotation and the check.
            var parent = CreateParent();
            var container = CreateFixedWidthTextBox(parent);
            container.InnerRotationAnchor = RotationAnchor.Middle;
            var bg = GetBackgroundBounds(container);

            container.InnerRotation = 90;
            container.TextBody.Width = 100;

            Assert.AreEqual(container.BoxHeight, bg.Width, 0.001);
            Assert.AreEqual(container.BoxWidth, bg.Height, 0.001);
            Assert.AreEqual(container.BoxCenter.X, bg.Left + bg.Width / 2d, 0.001);
        }

        [TestMethod]
        public void Live_BackgroundBounds_IgnoreRotatedAncestors()
        {
            //A data label in a rotated pie: the label group is counter-rotated, the series group rotated.
            //The background bounds are in the inner group's own coordinates, so they do not depend on the ancestors.
            var parent = CreateParent();
            var reference = CreateTextBox(parent);
            reference.InnerRotationAnchor = RotationAnchor.Middle;
            reference.InnerRotation = -30;
            var expected = GetBackgroundBounds(reference);

            var seriesGroup = new GroupRenderItem(parent);
            seriesGroup.RotationPoint = new TranformPoint(250, 250);
            seriesGroup.LocalRotation = 60;
            var labelGroup = new GroupRenderItem(seriesGroup);
            labelGroup.Left = 300;
            labelGroup.Top = 40;
            labelGroup.RotationPoint = new TranformPoint(11, 12);
            labelGroup.LocalRotation = -60;
            //The text body wraps at its parent's size.
            labelGroup.Width = 500;
            labelGroup.Height = 500;
            var container = CreateTextBox(labelGroup);
            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = -30;
            var bg = GetBackgroundBounds(container);

            Assert.AreEqual(expected.Left, bg.Left, 0.001);
            Assert.AreEqual(expected.Top, bg.Top, 0.001);
            Assert.AreEqual(expected.Width, bg.Width, 0.001);
            Assert.AreEqual(expected.Height, bg.Height, 0.001);
        }
        #endregion
    }
}
