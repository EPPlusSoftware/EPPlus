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
    /// Tests for the text box members TextContainer took over from the removed RenderTextbox class.
    /// They cover the points where TextContainer and RenderTextbox differ, and where a mistake
    /// would move or resize text without failing to compile:
    /// - the background rectangle is lazy, so containers that never use it (axis labels) are unchanged
    /// - BoxWidth/BoxHeight are unrotated, unlike the overridden Width/Height
    /// - the Middle rotation anchor must use the unrotated box, not the overridden Width/Height
    /// - PrepareForRender applies auto size before it sizes the rectangle
    /// - the TextBody setter moves the body into the margin group
    /// Only the bundled test fonts are used, so the tests do not depend on installed fonts.
    /// </summary>
    [TestClass]
    public class TextContainerTextBoxTests : FontTestBase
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
            //Created outside the margin group on purpose: the setter must move it there.
            container.TextBody = new SvgTextBodyRenderItem(TestFolderContext, parent, true);
            container.TextBody.AddParagraph(new RichTextFormatSimple(text, "Roboto", 11f));
            Assert.IsTrue(container.TextBody.Width > 0, "Precondition: the text body has a width.");
            Assert.IsTrue(container.TextBody.Height > 0, "Precondition: the text body has a height.");
            return container;
        }

        private static TextContainer CreateTextBoxWithMargins(GroupRenderItem parent, double left = 3, double top = 1.5, double right = 4, double bottom = 2.5)
        {
            var container = CreateTextBox(parent);
            container.LeftMargin = left;
            container.TopMargin = top;
            container.RightMargin = right;
            container.BottomMargin = bottom;
            return container;
        }

        private static string RenderSvg(BoundingBox bounds, params Transform[] items)
        {
            var sb = new StringBuilder();
            var renderer = new SvgShapeRenderer(bounds, sb, new SvgRenderOptions());
            renderer.Render(items.ToList());
            return sb.ToString();
        }

        private static int CountOf(string s, string value)
        {
            int count = 0, ix = 0;
            while ((ix = s.IndexOf(value, ix, StringComparison.Ordinal)) >= 0)
            {
                count++;
                ix += value.Length;
            }
            return count;
        }

        private static double ExpectedRotatedWidth(double w, double h, double degrees)
        {
            var r = degrees * Math.PI / 180d;
            return w * Math.Abs(Math.Cos(r)) + h * Math.Abs(Math.Sin(r));
        }

        private static double ExpectedRotatedHeight(double w, double h, double degrees)
        {
            var r = degrees * Math.PI / 180d;
            return w * Math.Abs(Math.Sin(r)) + h * Math.Abs(Math.Cos(r));
        }
        #endregion

        #region Lazy background rectangle
        [TestMethod]
        public void Rectangle_IsNotCreated_UntilRead()
        {
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent);

            Assert.IsFalse(container.ChildObjects.OfType<RectRenderItem>().Any(r => r.Name == "Textbox_BG"),
                "The background rectangle must not exist before Rectangle is read, or every axis label would get one.");
            Assert.IsInstanceOfType(container.ChildObjects[0], typeof(GroupRenderItem), "The first child should still be the inner group.");

            var svg = RenderSvg(parent, parent);
            Assert.AreEqual(0, CountOf(svg, "data-name=\"Textbox_BG\""), "No background rectangle should be rendered when Rectangle was never read.");
        }

        [TestMethod]
        public void Rectangle_IsTheSameInstance_FirstInRotationGroup()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var boxGroup = (BoundingBox)container.TextBody.Parent.Parent;
            container.HasBackground = true;

            var first = container.Rectangle;
            var second = container.Rectangle;

            Assert.AreSame(first, second, "Rectangle must return the same instance every time.");
            Assert.AreEqual("RotationOffset", boxGroup.Name, "Precondition: the margin group's parent is the rotation offset group.");
            Assert.AreEqual("Rotation", boxGroup.Parent.Name, "Precondition: the offset group's parent is the rotation group.");
            Assert.AreSame(boxGroup, first.Parent, "The rectangle must be under the rotation group so it turns with InnerRotation.");
            Assert.AreSame(first, boxGroup.ChildObjects[0], "The rectangle must be the first child so it is drawn below the text.");
            Assert.AreEqual(1, boxGroup.ChildObjects.OfType<RectRenderItem>().Count(r => r.Name == "Textbox_BG"));
            Assert.AreEqual(0d, first.Left, Delta);
            Assert.AreEqual(0d, first.Top, Delta);
        }

        [TestMethod]
        public void Rectangle_FollowsBoxSize_WhenMarginsChangeAfterFirstRead()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);

            var rect = container.Rectangle;
            var widthBefore = rect.Width;
            var heightBefore = rect.Height;

            container.LeftMargin = 5;
            container.RightMargin = 7;
            container.TopMargin = 2;
            container.BottomMargin = 3;

            rect = container.Rectangle;
            Assert.AreEqual(widthBefore + 12, rect.Width, Delta);
            Assert.AreEqual(heightBefore + 5, rect.Height, Delta);
            Assert.AreEqual(container.BoxWidth, rect.Width, Delta);
            Assert.AreEqual(container.BoxHeight, rect.Height, Delta);
        }
        #endregion

        #region Box size
        [TestMethod]
        public void BoxSize_IsMarginsPlusTextBody()
        {
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent, 3, 1.5, 4, 2.5);
            var body = container.TextBody;

            Assert.AreEqual(3 + body.Width + 4 + body.Left, container.BoxWidth, Delta);
            Assert.AreEqual(1.5 + body.Height + 2.5 + body.Top, container.BoxHeight, Delta);
        }

        [TestMethod]
        public void BoxSize_IncludesTextBodyOffset()
        {
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent);
            var width = container.BoxWidth;
            var height = container.BoxHeight;

            container.TextBody.Left = 15;
            container.TextBody.Top = 10;

            Assert.AreEqual(width + 15, container.BoxWidth, Delta);
            Assert.AreEqual(height + 10, container.BoxHeight, Delta);
        }

        [TestMethod]
        public void Width_IgnoresTheContainersOwnRotation_WhileRotatedWidthIncludesIt()
        {
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent);
            var boxWidth = container.BoxWidth;
            var boxHeight = container.BoxHeight;
            Assert.IsTrue(boxWidth - boxHeight > 5, "Precondition: the box must be clearly wider than it is high.");

            container.Rotation = 90;

            Assert.AreEqual(boxWidth, container.BoxWidth, Delta, "BoxWidth must not change with rotation.");
            Assert.AreEqual(boxHeight, container.BoxHeight, Delta, "BoxHeight must not change with rotation.");
            Assert.AreEqual(boxWidth, container.Width, Delta, "The container's own rotation turns the container, not its content.");
            Assert.AreEqual(boxHeight, container.Height, Delta);
            Assert.AreEqual(boxHeight, container.RotatedWidth, Delta, "RotatedWidth is the width on the page.");
            Assert.AreEqual(boxWidth, container.RotatedHeight, Delta);
        }

        [TestMethod]
        public void Width_IncludesInnerRotation()
        {
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent);
            var boxWidth = container.BoxWidth;
            var boxHeight = container.BoxHeight;

            container.InnerRotation = 90;

            Assert.AreEqual(boxHeight, container.Width, Delta, "The container contains the turned box.");
            Assert.AreEqual(boxWidth, container.Height, Delta);
            Assert.AreEqual(container.Width, container.Size.X, Delta);
            Assert.AreEqual(container.Height, container.Size.Y, Delta);
        }

        [TestMethod]
        public void ParentRotation_DoesNotChangeWidth()
        {
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent);
            container.InnerRotation = 30;
            var width = container.Width;
            var height = container.Height;

            parent.Rotation = 45;

            Assert.AreEqual(width, container.Width, Delta);
            Assert.AreEqual(height, container.Height, Delta);
        }
        #endregion

        #region Rotated size
        [TestMethod]
        [DataRow(0d)]
        [DataRow(30d)]
        [DataRow(45d)]
        [DataRow(90d)]
        [DataRow(-90d)]
        [DataRow(180d)]
        [DataRow(-135d)]
        public void RotatedBoxSize_MatchesRotatedRectangle(double rotation)
        {
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent);
            container.Rotation = rotation;

            var w = container.BoxWidth;
            var h = container.BoxHeight;
            Assert.AreEqual(ExpectedRotatedWidth(w, h, rotation), container.RotatedWidth, Delta);
            Assert.AreEqual(ExpectedRotatedHeight(w, h, rotation), container.RotatedHeight, Delta);

            //The rotated background rectangle must cover the same area.
            var bounds = container.Rectangle.GetGlobalBoundingbox();
            Assert.AreEqual(container.RotatedWidth, bounds.Width, 0.001);
            Assert.AreEqual(container.RotatedHeight, bounds.Height, 0.001);
        }

        [TestMethod]
        public void RotatedBoxSize_QuarterTurn_SwapsWidthAndHeight()
        {
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent);
            container.Rotation = -90;

            Assert.AreEqual(container.BoxHeight, container.RotatedWidth, Delta);
            Assert.AreEqual(container.BoxWidth, container.RotatedHeight, Delta);
        }

        [TestMethod]
        public void RotatedBoxSize_UsesTotalRotation_IncludingParent()
        {
            var parent = CreateParent();
            parent.LocalRotation = 30;
            var container = CreateTextBoxWithMargins(parent);

            container.Rotation = 60; //Total rotation; the local rotation becomes 30.

            Assert.AreEqual(30d, container.LocalRotation, Delta);
            Assert.AreEqual(ExpectedRotatedWidth(container.BoxWidth, container.BoxHeight, 60), container.RotatedWidth, Delta);
            Assert.AreEqual(ExpectedRotatedHeight(container.BoxWidth, container.BoxHeight, 60), container.RotatedHeight, Delta);
        }
        #endregion

        #region Rotation point
        [TestMethod]
        public void MiddleAnchor_RotationPointIsCentreOfUnrotatedBox()
        {
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent);
            var rotationGroup = (BoundingBox)container.TextBody.Parent.Parent.Parent;

            container.InnerRotationAnchor = RotationAnchor.Middle;

            Assert.AreEqual(container.BoxWidth / 2, container.BoxCenter.X, Delta);
            Assert.AreEqual(container.BoxHeight / 2, container.BoxCenter.Y, Delta);
            Assert.AreEqual(container.BoxCenter.X, rotationGroup.LocalPosition.X, Delta);
            Assert.AreEqual(container.BoxCenter.Y, rotationGroup.LocalPosition.Y, Delta);
        }

        [TestMethod]
        public void MiddleAnchor_RotationPointIsTheSame_AfterRotating()
        {
            //The overridden Width/Height are the rotated bounds, so a centre taken from them after rotating would be wrong.
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent);
            var rotationGroup = (BoundingBox)container.TextBody.Parent.Parent.Parent;
            var expectedX = container.BoxWidth / 2;
            var expectedY = container.BoxHeight / 2;

            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = 90;

            Assert.AreEqual(expectedX, rotationGroup.LocalPosition.X, Delta);
            Assert.AreEqual(expectedY, rotationGroup.LocalPosition.Y, Delta);
            Assert.AreNotEqual(container.Width / 2, rotationGroup.LocalPosition.X, 0.5,
                "The rotation point must not be taken from the rotated width.");
        }

        [TestMethod]
        public void MiddleAnchor_InnerRotationIsWrittenToSvgTransform()
        {
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent);
            container.Rectangle.Style.FillColor = "#ff0000";
            container.InnerRotationAnchor = RotationAnchor.Middle;
            container.InnerRotation = 45;

            var svg = RenderSvg(parent, parent);

            var rotation = TextContainerSvgRotation.GetSingle(svg);
            Assert.AreEqual(45d, rotation.Angle, 0.0001, "The rotation group should be rotated. SVG: " + svg);
            Assert.AreEqual(TextContainerSvgRotation.ToPixels(container.BoxCenter.X), rotation.PivotX, 0.01, "The rotation group should be placed on the box centre. SVG: " + svg);
            Assert.AreEqual(TextContainerSvgRotation.ToPixels(container.BoxCenter.Y), rotation.PivotY, 0.01, "The rotation group should be placed on the box centre. SVG: " + svg);
            Assert.AreEqual(-rotation.PivotX, rotation.OffsetX, 0.01, "The box should be moved back from the rotation point. SVG: " + svg);
            Assert.AreEqual(-rotation.PivotY, rotation.OffsetY, 0.01, "The box should be moved back from the rotation point. SVG: " + svg);
        }
        #endregion

        #region Background rectangle without preparation
        [TestMethod]
        public void Rectangle_IsSizedToTheBox_WithoutPreparation()
        {
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent);
            container.TextBody.AutoSize = false;

            var rect = container.Rectangle;
            Assert.AreEqual(0d, rect.Left, Delta);
            Assert.AreEqual(0d, rect.Top, Delta);
            Assert.AreEqual(container.BoxWidth, rect.Width, Delta);
            Assert.AreEqual(container.BoxHeight, rect.Height, Delta);
            Assert.AreEqual(container.BoxWidth, container.Size.X, Delta);
            Assert.AreEqual(container.BoxHeight, container.Size.Y, Delta);
        }

        [TestMethod]
        public void Rectangle_FollowsTheTextBody_WhenAutoSizeIsOff()
        {
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent, 3, 1.5, 4, 2.5);
            container.TextBody.AutoSize = false;
            container.TextBody.Width = 200;

            Assert.AreEqual(200d, container.TextBody.Width, Delta);
            Assert.AreEqual(207d, container.Rectangle.Width, Delta);
        }

        [TestMethod]
        public void Container_IsDrawnWithItsParent_WithoutBeingAddedToARenderList()
        {
            //The container is reached through its parent like any other child, so nothing has to add it or prepare it.
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent);
            container.HasBackground = true;
            container.Rectangle.Style.FillColor = "#F9F6C4";

            Assert.IsTrue(parent.ChildObjects.Contains(container));
            var svg = RenderSvg(parent, parent);
            Assert.AreEqual(1, CountOf(svg, "data-name=\"Textbox_BG\""));
            Assert.AreEqual(0, CountOf(svg, "<title>TextBox group</title>"), "The annotation titles are no longer added.");
        }
        #endregion

        #region TextBody setter
        [TestMethod]
        public void Constructor_WithContext_LeavesAUsableTextBody()
        {
            var parent = CreateParent();
            var container = new TextContainer(parent, TestFolderContext);

            Assert.IsNotNull(container.TextBody);
            container.AddText("Made by the constructor");

            Assert.IsTrue(container.BoxWidth > 0);
            var svg = RenderSvg(parent, parent);
            Assert.AreEqual(1, CountOf(svg, "Made by the constructor"));
        }

        [TestMethod]
        public void Constructor_RequiresAContext()
        {
            var parent = CreateParent();
            Assert.ThrowsExactly<ArgumentNullException>(() => new TextContainer(parent, null));
        }

        [TestMethod]
        [DataRow("Width")]
        [DataRow("Height")]
        [DataRow("Size")]
        public void SettingTheSize_Throws_AndLeavesTheSizeToTheContent(string property)
        {
            var parent = CreateParent();
            var container = new TextContainer(parent, TestFolderContext);
            container.AddText("Sized by its text");
            var before = container.Size;

            var ex = Assert.ThrowsExactly<InvalidOperationException>(() =>
            {
                switch (property)
                {
                    case "Width": container.Width = 500; break;
                    case "Height": container.Height = 500; break;
                    default: container.Size = new EPPlus.Graphics.Geometry.Vector2(500, 500); break;
                }
            });

            Assert.AreEqual("Container size can not be set. Size decided by content", ex.Message);
            Assert.AreEqual(before.X, container.Size.X, 1e-9);
            Assert.AreEqual(before.Y, container.Size.Y, 1e-9);
        }

        [TestMethod]
        public void TextBodySetter_TakesTheReplacedBodyOut()
        {
            var parent = CreateParent();
            var container = new TextContainer(parent, TestFolderContext);
            var first = container.TextBody;
            first.AddParagraph(new RichTextFormatSimple("FirstBody", "Roboto", 11f));

            container.TextBody = new SvgTextBodyRenderItem(TestFolderContext, parent, true);
            container.TextBody.AddParagraph(new RichTextFormatSimple("SecondBody", "Roboto", 11f));

            Assert.IsNull(first.Parent, "The replaced body must leave the margin group.");
            var svg = RenderSvg(parent, parent);
            Assert.AreEqual(0, CountOf(svg, "FirstBody"));
            Assert.AreEqual(1, CountOf(svg, "SecondBody"));
        }

        [TestMethod]
        public void TextBodySetter_MovesBodyIntoMarginGroup()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            var body = container.TextBody;

            Assert.AreNotSame(parent, body.Parent, "The body should no longer be a child of the parent it was created in.");
            Assert.IsFalse(parent.ChildObjects.Contains(body));
            Assert.AreEqual("MarginGroup", body.Parent.Name);
            Assert.IsTrue(body.Parent.ChildObjects.Contains(body));
        }

        [TestMethod]
        public void TextBodySetter_MarginsMoveBodyGlobally_NotLocally()
        {
            var parent = CreateParent();
            var container = CreateTextBox(parent);
            container.Left = 100;
            container.Top = 50;

            container.LeftMargin = 10;
            container.TopMargin = 5;

            Assert.AreEqual(0d, container.TextBody.Left, Delta);
            Assert.AreEqual(0d, container.TextBody.Top, Delta);
            Assert.AreEqual(110d, container.TextBody.Position.X, Delta);
            Assert.AreEqual(55d, container.TextBody.Position.Y, Delta);
        }

        [TestMethod]
        public void TextBodySetter_IsNoOp_WhenBodyIsAlreadyInMarginGroup()
        {
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent);
            var body = container.TextBody;
            var marginGroup = body.Parent;
            var localPosition = body.LocalPosition;

            container.TextBody = body;

            Assert.AreSame(marginGroup, body.Parent);
            Assert.AreEqual(1, marginGroup.ChildObjects.Count(c => ReferenceEquals(c, body)), "The body must not be added twice.");
            Assert.AreEqual(localPosition.X, body.LocalPosition.X, Delta);
            Assert.AreEqual(localPosition.Y, body.LocalPosition.Y, Delta);
        }
        #endregion

        #region SVG output
        [TestMethod]
        public void Svg_BackgroundIsDrawnBeforeText_WithItsFill()
        {
            var parent = CreateParent();
            var container = CreateTextBoxWithMargins(parent);
            container.HasBackground = true;
            container.Rectangle.Style.FillColor = "#F9F6C4";

            var svg = RenderSvg(parent, parent);

            var rectIx = svg.IndexOf("data-name=\"Textbox_BG\"", StringComparison.Ordinal);
            var textIx = svg.IndexOf("<text", StringComparison.Ordinal);
            Assert.IsTrue(rectIx >= 0, "The background rectangle was not rendered. SVG: " + svg);
            Assert.IsTrue(textIx >= 0, "No text was rendered. SVG: " + svg);
            Assert.IsTrue(rectIx < textIx, "The background rectangle must come before the text so it is drawn below it.");
            Assert.AreEqual(1, CountOf(svg, "data-name=\"Textbox_BG\""));
            StringAssert.Contains(svg, "#F9F6C4");
        }

        [TestMethod]
        public void Svg_SameText_BoxAndPlainContainer_RenderSameTextOnce()
        {
            //A container used as a text box and one that is not should both render the text exactly once.
            var parent = CreateParent();
            var plain = CreateTextBox(parent, "PlainLabel");
            var boxed = CreateTextBox(parent, "BoxedLabel");
            boxed.Top = 100;
            boxed.HasBackground = true;
            boxed.Rectangle.Style.FillColor = "none";

            var svg = RenderSvg(parent, parent);

            Assert.AreEqual(1, CountOf(svg, "PlainLabel"));
            Assert.AreEqual(1, CountOf(svg, "BoxedLabel"));
            Assert.AreEqual(1, CountOf(svg, "data-name=\"Textbox_BG\""), "Only the container used as a text box should have a background rectangle.");
        }
        #endregion
    }
}
