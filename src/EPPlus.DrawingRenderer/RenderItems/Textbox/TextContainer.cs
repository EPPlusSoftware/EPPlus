using EPPlus.DrawingRenderer.RenderItems.SvgItem;
using EPPlus.Fonts.OpenType;
using EPPlus.Graphics;
using EPPlus.Fonts.OpenType.Integration.DataHolders;
using EPPlus.DrawingRenderer.Utils;
using EPPlus.Export.ImageRenderer.RenderItems.SvgItem;
using Vector2 = EPPlus.Graphics.Geometry.Vector2;

namespace EPPlus.DrawingRenderer.RenderItems.Textbox
{
    public enum RotationAnchor
    {
        TopLeft = 1,
        Middle = 2
    }

    /// <summary>
    /// A text box: text inside margins, with an optional background (<see cref="Rectangle"/>, drawn when <see cref="HasBackground"/> is true).
    /// Its size is decided by the content: setting <see cref="Size"/>, <see cref="Width"/> or <see cref="Height"/> throws.
    /// <para>
    /// <see cref="InnerRotation"/> turns the box in place around <see cref="InnerRotationAnchor"/>.
    /// <para>
    /// <see cref="Size"/> is always the size of the inner content's axis-aligned bounds (in the container's own axes), 
    /// even when the content is rotated,
    /// and the turned box starts at <see cref="ContentOffset"/>, which can be negative. Once the box is turned:
    /// </para>
    /// <list type="bullet">
    /// <item><see cref="BoundingBox.Right"/>/<see cref="BoundingBox.Bottom"/> are its edges only while <see cref="ContentOffset"/> is 0,0;
    /// <see cref="BoundingBox.GlobalRight"/>/<see cref="BoundingBox.GlobalBottom"/> also need the container and its parents unrotated.
    /// <see cref="AlignLeftWithXPos"/>/<see cref="AlignTopWithYPos"/> make the offset 0.</item>
    /// <item>The Align methods move the content once: call them after the text and <see cref="InnerRotation"/> are final.</item>
    /// <item><see cref="RotatedWidth"/>/<see cref="RotatedHeight"/> are larger than the box on the page when <see cref="InnerRotation"/>
    /// and a rotation of the container or a parent are both set.</item>
    /// </list>
    /// </para>
    /// </summary>
    public class TextContainer : GroupRenderItem
    {
        RenderContext _renderContext;

        /// <summary>
        /// Creates a container with an empty text body that wraps at the parent's size.
        /// </summary>
        /// <param name="parent">The parent</param>
        /// <param name="context">The render context fonts are measured with. Required: share one between containers, so the fonts are loaded once.</param>
        public TextContainer(BoundingBox parent, RenderContext context) : this(parent, context, true)
        {
        }

        /// <summary>
        /// Creates a container, with or without a text body. A subclass that sets its own <see cref="TextBody"/> passes false.
        /// </summary>
        /// <param name="parent">The parent</param>
        /// <param name="context">The render context fonts are measured with. Required.</param>
        /// <param name="createTextBody">Whether to create an empty text body</param>
        protected TextContainer(BoundingBox parent, RenderContext context, bool createTextBody) : base(parent)
        {
            _renderContext = context ?? throw new ArgumentNullException(nameof(context));
            Init();
            if (createTextBody)
            {
                TextBody = new SvgTextBodyRenderItem(_renderContext, _marginGroup, true);
                TextBody.MaxWidth = Parent.Size.X;
                TextBody.MaxHeight = Parent.Size.Y;
            }
        }

        protected RenderTextBody _textBody;

        /// <summary>
        /// The text. Any text body can be set; it is moved into the margin group, so the margins place it.
        /// The body it replaces is taken out of the margin group, so it is no longer drawn.
        /// </summary>
        public RenderTextBody TextBody
        {
            get { return _textBody; }
            set
            {
                if (_textBody != null && _textBody != value && _textBody.Parent == _marginGroup)
                {
                    _textBody.Parent = null;
                }
                _textBody = value;
                //Margins should affect the text body's global position in real-time.
                //A no-op when the body was already created inside the margin group.
                if (_textBody != null)
                {
                    _textBody.Parent = _marginGroup;
                }
            }
        }
        protected GroupRenderItem _marginGroup;

        protected GroupRenderItem _innerGroup;
        //The rotation point: a group at the pivot that holds InnerRotation (see GetRotationPivot).
        protected GroupRenderItem _rotationGroup;
        //Moves the box back from the pivot, so unrotated the box starts where the rotation group's parent starts.
        GroupRenderItem _pivotOffsetGroup;

        RectRenderItem marginGroupFill;

        RectRenderItem bgFillRect;

        //Nothing below needs a layout call after it changes: every size, position and rotation point
        //that depends on it is either stored in the hierarchy or computed when it is read (see the "Computed parts" region).

        /// <summary>
        /// The space between the left edge of the box and the text. Stored as the margin group's position, so the text follows it.
        /// </summary>
        public double LeftMargin
        {
            get { return _marginGroup.Left; }
            set { _marginGroup.Left = value; }
        }

        /// <summary>
        /// The space between the top edge of the box and the text. Stored as the margin group's position, so the text follows it.
        /// </summary>
        public double TopMargin
        {
            get { return _marginGroup.Top; }
            set { _marginGroup.Top = value; }
        }

        /// <summary>
        /// The space between the text and the right edge of the box. Only the box size uses it.
        /// </summary>
        public double RightMargin { get; set; }

        /// <summary>
        /// The space between the text and the bottom edge of the box. Only the box size uses it.
        /// </summary>
        public double BottomMargin { get; set; }

        /// <summary>
        /// Turns the text box (text and <see cref="Rectangle"/>) inside the container, in degrees, around <see cref="InnerRotationAnchor"/>.
        /// The container's <see cref="Size"/> becomes the turned box's, and <see cref="ContentOffset"/> where it starts, which is often not 0,0:
        /// <see cref="BoundingBox.Right"/>/<see cref="BoundingBox.Bottom"/> (and the global versions) are then not the turned box's edges.
        /// A previous <see cref="AlignLeftWithXPos"/>/<see cref="AlignTopWithYPos"/> is not redone; call it again after changing this.
        /// </summary>
        public virtual double InnerRotation
        {
            get
            {
                return _rotationGroup.LocalRotation;
            }
            set
            {
                _rotationGroup.LocalRotation = value;
            }
        }

        /// <summary>
        /// Stacked vertical text. Each character is placed upright on a line of its own, as Excel does for vert="wordArtVert".
        /// Set it before adding text. Setting it afterwards lays out the existing paragraphs again.
        /// Stacked text is not rotated, so leave <see cref="InnerRotation"/> at 0.
        /// </summary>
        public bool Stacked
        {
            get
            {
                return TextBody != null && TextBody.Stacked;
            }
            set
            {
                if (TextBody == null || TextBody.Stacked == value) return;
                TextBody.Stacked = value;
                if (TextBody.Paragraphs.Count > 0)
                {
                    foreach (var p in TextBody.Paragraphs)
                    {
                        p.Relayout();
                    }
                    TextBody.RecalculateParagraphs(true);
                }
            }
        }

        private void Init()
        {
            Name = "TextContainer";


            _innerGroup = new GroupRenderItem(this);
            _innerGroup.Name = "innerGroup/Position adjust";

            //The parts that depend on the measured text (see the "Computed parts" region) read the container when read, so they are never stale.

            //The axis-aligned bounds of the turned box: the container's Size, drawn. Only filled when the owner asks for it
            //(e.g. ChartAxisRenderer via GetStyleBg().SetDrawingPropertiesFill).
            bgFillRect = new TurnedBoundsRect(_innerGroup, this);
            bgFillRect.Style.FillColor = "none";

            //A Transform turns around its own origin, so InnerRotation is held by a group placed at the rotation point,
            //and the group under it moves the box back by the same amount. Unrotated, the box is where it would be without the pivot.
            _rotationGroup = new PivotGroup(_innerGroup, this, false);
            _rotationGroup.Name = "Rotation";
            _pivotOffsetGroup = new PivotGroup(_rotationGroup, this, true);
            _pivotOffsetGroup.Name = "RotationOffset";

            //The fill covers the whole text box (margins included) and is the text box background (see Rectangle).
            //It is the first child of the offset group, at 0,0: it is drawn below the text, turns with both
            //Rotation and InnerRotation, and its local Left/Top/Right/Bottom are those of the box.
            marginGroupFill = new BoxRect(_pivotOffsetGroup, this);
            SetHelperFill();

            //Its position is the left and top margins (see LeftMargin/TopMargin), so the text follows them.
            _marginGroup = new GroupRenderItem(_pivotOffsetGroup);
            _marginGroup.Name = "MarginGroup";
        }

        /// <summary>
        /// The point InnerRotation turns the box around, relative to where the box starts:
        /// <see cref="BoxCenter"/> with <see cref="RotationAnchor.Middle"/>, 0,0 with <see cref="RotationAnchor.TopLeft"/>.
        /// </summary>
        Vector2 GetRotationPivot()
        {
            if (InnerRotationAnchor == RotationAnchor.Middle && _marginGroup != null)
            {
                return BoxCenter;
            }
            return Vector2.Zero;
        }

        /// <summary>
        /// The axis-aligned bounds of the turned box in the inner group's own coordinates (bgFillRect's parent).
        /// Only the local matrices between the fill and the inner group are used, so the container's parents do not matter.
        /// </summary>
        Rect GetBoundsInInnerGroup()
        {
            if (marginGroupFill == null || _pivotOffsetGroup == null || _rotationGroup == null)
            {
                return new Rect(0, 0);
            }
            var toInnerGroup = marginGroupFill.GetLocalMatrix() * _pivotOffsetGroup.GetLocalMatrix() * _rotationGroup.GetLocalMatrix();
            var size = marginGroupFill.Size;
            var p0 = new Vector2(0, 0) * toInnerGroup;
            var p1 = new Vector2(size.X, 0) * toInnerGroup;
            var p2 = new Vector2(0, size.Y) * toInnerGroup;
            var p3 = new Vector2(size.X, size.Y) * toInnerGroup;
            return new Rect(
                Math.Min(Math.Min(p0.X, p1.X), Math.Min(p2.X, p3.X)),
                Math.Min(Math.Min(p0.Y, p1.Y), Math.Min(p2.Y, p3.Y)),
                Math.Max(Math.Max(p0.X, p1.X), Math.Max(p2.X, p3.X)),
                Math.Max(Math.Max(p0.Y, p1.Y), Math.Max(p2.Y, p3.Y)));
        }

        Vector2 GetBoundsPosition()
        {
            var bounds = GetBoundsInInnerGroup();
            return new Vector2(bounds.Left, bounds.Top);
        }

        Vector2 GetBoundsSize()
        {
            var bounds = GetBoundsInInnerGroup();
            return new Vector2(bounds.Width, bounds.Height);
        }

        /// <summary>
        /// The size of what the container holds: the text box turned by <see cref="InnerRotation"/>, measured in the container's own coordinates.
        /// It is the size of the background bounds (<see cref="GetStyleBg"/>), which start at <see cref="ContentOffset"/>.
        /// Like an SVG getBBox, it includes the content's rotation but not the container's own <see cref="Transform.Rotation"/> or its parents';
        /// use <see cref="BoundingBox.RotatedWidth"/>/<see cref="BoundingBox.RotatedHeight"/> for the size on the page.
        /// <see cref="BoundingBox.Right"/>/<see cref="BoundingBox.Bottom"/> (and the global versions) add this size to the container's position,
        /// so they are the turned box's edges only while <see cref="ContentOffset"/> is 0,0.
        /// Computed when read, so it is never stale. It cannot be set: setting it (or Width/Height) throws an <see cref="InvalidOperationException"/>.
        /// </summary>
        public override Vector2 Size
        {
            //The margin group is null while the base constructor and Init run.
            get { return _marginGroup == null ? base.Size : GetBoundsSize(); }
            set
            {
                //The base constructors set a size before the content exists. After that the size follows the content.
                if (_marginGroup != null)
                {
                    throw new InvalidOperationException("Container size can not be set. Size decided by content");
                }
                base.Size = value;
            }
        }

        /// <summary>
        /// The width of the container, <see cref="Size"/>.X: the text box turned by <see cref="InnerRotation"/>, without the container's own rotation.
        /// Use <see cref="BoxWidth"/> for the unturned box and <see cref="BoundingBox.RotatedWidth"/> for the width on the page.
        /// </summary>
        public override double Width
        {
            get
            {
                return Size.X;
            }
        }

        /// <summary>
        /// The height of the container, <see cref="Size"/>.Y: the text box turned by <see cref="InnerRotation"/>, without the container's own rotation.
        /// Use <see cref="BoxHeight"/> for the unturned box and <see cref="BoundingBox.RotatedHeight"/> for the height on the page.
        /// </summary>
        public override double Height
        {
            get
            {
                return Size.Y;
            }
        }

        /// <summary>
        /// The width on the page: the box turned by <see cref="InnerRotation"/> and by the container's and its parents' rotation.
        /// It is the width of the box around the corners of <see cref="Size"/>, so with both <see cref="InnerRotation"/> and
        /// <see cref="Transform.Rotation"/> set it is the box around an already turned box, and larger than the text box on the page.
        /// </summary>
        public override double RotatedWidth
        {
            get
            {
                return base.RotatedWidth;
            }
        }

        /// <summary>
        /// The height on the page: the box turned by <see cref="InnerRotation"/> and by the container's and its parents' rotation.
        /// It is the height of the box around the corners of <see cref="Size"/>, so with both <see cref="InnerRotation"/> and
        /// <see cref="Transform.Rotation"/> set it is the box around an already turned box, and larger than the text box on the page.
        /// </summary>
        public override double RotatedHeight
        {
            get
            {
                return base.RotatedHeight;
            }
        }

        /// <summary>
        /// Where the turned box (the background bounds, <see cref="Size"/>) starts, in the container's own coordinates.
        /// <see cref="InnerRotation"/> turns the box in place around <see cref="InnerRotationAnchor"/>, so the turned box can
        /// stick out left of or above the container's origin: this is then negative. Computed when read.
        /// <see cref="AlignLeftWithXPos"/>/<see cref="AlignTopWithYPos"/> move the content so it is 0.
        /// </summary>
        public Vector2 ContentOffset
        {
            get
            {
                return _innerGroup.LocalPosition + GetBoundsPosition();
            }
        }

        /// <summary>
        /// Moves the content so the turned box starts at the container's left (<see cref="ContentOffset"/>.X becomes 0),
        /// so <see cref="BoundingBox.Left"/> and <see cref="BoundingBox.Right"/> are the turned box's edges.
        /// The move is stored, not kept up to date: call it after the text and <see cref="InnerRotation"/> are final,
        /// or again after changing either. Calling it again without changes does nothing.
        /// </summary>
        public void AlignLeftWithXPos()
        {
            _innerGroup.LocalPosition = new Vector2(_innerGroup.LocalPosition.X - ContentOffset.X, _innerGroup.LocalPosition.Y);
        }

        /// <summary>
        /// Moves the content so the turned box starts at the container's top (<see cref="ContentOffset"/>.Y becomes 0),
        /// so <see cref="BoundingBox.Top"/> and <see cref="BoundingBox.Bottom"/> are the turned box's edges.
        /// The move is stored, not kept up to date: call it after the text and <see cref="InnerRotation"/> are final,
        /// or again after changing either. Calling it again without changes does nothing.
        /// </summary>
        public void AlignTopWithYPos()
        {
            _innerGroup.LocalPosition = new Vector2(_innerGroup.LocalPosition.X, _innerGroup.LocalPosition.Y - ContentOffset.Y);
        }

        /// <summary>
        /// Adds a paragraph of text. The box grows with it; an earlier <see cref="AlignLeftWithXPos"/>/<see cref="AlignTopWithYPos"/> is not redone.
        /// </summary>
        public void AddText(string text)
        {
            TextBody.AddParagraph(text);
            TextBody.RecalculateParagraphs(true);
        }

        /// <summary>
        /// Adds a paragraph of formatted text. The box grows with it; an earlier <see cref="AlignLeftWithXPos"/>/<see cref="AlignTopWithYPos"/> is not redone.
        /// </summary>
        public void AddRichText(IRichTextFormatSimple rt)
        {
            TextBody.AddParagraph(rt);
            TextBody.RecalculateParagraphs(true);
        }


        /// <summary>
        /// The point <see cref="InnerRotation"/> turns the text box (text and <see cref="Rectangle"/>) around.
        /// <see cref="RotationAnchor.Middle"/> is the centre of the box, <see cref="BoxCenter"/>; <see cref="RotationAnchor.TopLeft"/> (the default) is where the box starts.
        /// <see cref="Transform.Rotation"/> (the whole container) always turns around the container's top-left corner.
        /// The pivot and offset groups read it every time their position is read, so it can be changed at any time.
        /// </summary>
        public RotationAnchor InnerRotationAnchor { get; set; } = RotationAnchor.TopLeft;

        public RenderItemStyle GetStyleBg()
        {
            return bgFillRect.Style;
        }

        #region Text box layout
        //The text box: its background rectangle and its unrotated size.

        bool _hasBackground = false;

        /// <summary>
        /// The background rectangle of the text box, used for fill, border and effects.
        /// It is sized to <see cref="BoxWidth"/> x <see cref="BoxHeight"/>, sits at 0,0 where the box starts
        /// and turns with both <see cref="Transform.Rotation"/> and <see cref="InnerRotation"/>.
        /// It is always there; it is only drawn as a background when <see cref="HasBackground"/> is true.
        /// Reading it changes nothing, so it can be read for its size.
        /// </summary>
        public RectRenderItem Rectangle
        {
            get
            {
                //No sizing needed: the fill's size is always BoxWidth x BoxHeight.
                return marginGroupFill;
            }
        }

        /// <summary>
        /// Whether <see cref="Rectangle"/> is the text box background.
        /// Setting it to true names the rectangle "Textbox_BG" and makes it visible: the helper's own invisible fill
        /// (see SetHelperFill) is replaced by the fill a new rectangle gets. A fill colour or opacity set before is kept.
        /// Setting it back to false makes the rectangle an invisible helper again, which replaces its fill.
        /// False (the default) keeps it an invisible helper, e.g. for axis labels, which fill <see cref="GetStyleBg"/> instead.
        /// </summary>
        public bool HasBackground
        {
            get
            {
                return _hasBackground;
            }
            set
            {
                if (_hasBackground == value)
                {
                    return;
                }
                _hasBackground = value;
                if (value)
                {
                    marginGroupFill.Name = "Textbox_BG";
                    //Replace only what the helper set, property by property, so a style set before this is kept.
                    //Pattern and picture fills set no opacity, so the helper's 0 is replaced even when a colour was set.
                    var defaults = new RenderItemStyle();
                    if (marginGroupFill.Style.FillColor == HelperFillColor)
                    {
                        marginGroupFill.Style.FillColor = defaults.FillColor;
                    }
                    if (marginGroupFill.Style.FillOpacity == 0d)
                    {
                        marginGroupFill.Style.FillOpacity = defaults.FillOpacity;
                    }
                }
                else
                {
                    SetHelperFill();
                }
            }
        }

        const string HelperFillColor = "blue";

        void SetHelperFill()
        {
            marginGroupFill.Name = "MarginGroupFill";
            marginGroupFill.Style.FillColor = HelperFillColor;
            marginGroupFill.Style.FillOpacity = 0d;
        }

        /// <summary>
        /// The centre of the unrotated text box, relative to where the box starts.
        /// It is the rotation point used by <see cref="InnerRotationAnchor"/> with <see cref="RotationAnchor.Middle"/>.
        /// </summary>
        public Vector2 BoxCenter
        {
            get
            {
                return new Vector2(BoxWidth / 2d, BoxHeight / 2d);
            }
        }

        /// <summary>
        /// The centre of the text box in the parent's coordinates, computed when read.
        /// It includes the container's position and <see cref="InnerRotation"/>, so with <see cref="RotationAnchor.Middle"/>
        /// it does not move when the box turns. Use it as the rotation point of a parent-pivot group that turns the container with its siblings.
        /// </summary>
        public Vector2 BoxCenterInParent
        {
            get
            {
                var toParent = _pivotOffsetGroup.GetLocalMatrix() * _rotationGroup.GetLocalMatrix() * _innerGroup.GetLocalMatrix() * GetLocalMatrix();
                return BoxCenter * toParent;
            }
        }

        /// <summary>
        /// The unturned width of the text box: the margins plus the text body.
        /// Unlike <see cref="Width"/> it does not include <see cref="InnerRotation"/>.
        /// </summary>
        public double BoxWidth
        {
            get
            {
                return LeftMargin + (TextBody?.Width ?? 0D) + RightMargin + (TextBody?.Left ?? 0D);
            }
        }

        /// <summary>
        /// The unturned height of the text box: the margins plus the text body.
        /// Unlike <see cref="Height"/> it does not include <see cref="InnerRotation"/>.
        /// </summary>
        public double BoxHeight
        {
            get
            {
                return TopMargin + (TextBody?.Height ?? 0d) + BottomMargin + (TextBody?.Top ?? 0d);
            }
        }

        #endregion

        #region Computed parts
        //The values below are arithmetic on the measured text (callers change TextBody directly), so they cannot be
        //held by the hierarchy alone. Each part reads its container when read. A stored position is kept as an extra offset;
        //a stored size is ignored, so writing a computed size has no effect.
        //The container is null while the base constructors run, and the margin group until Init has created it.

        /// <summary>
        /// The text box background: sized to <see cref="BoxWidth"/> x <see cref="BoxHeight"/>.
        /// </summary>
        sealed class BoxRect : RectRenderItem
        {
            readonly TextContainer _container;

            public BoxRect(Transform parent, TextContainer container) : base(parent)
            {
                _container = container;
            }

            public override Vector2 Size
            {
                get
                {
                    if (_container?._marginGroup == null) return base.Size;
                    return new Vector2(_container.BoxWidth, _container.BoxHeight);
                }
                set { base.Size = value; }
            }
        }

        /// <summary>
        /// The axis-aligned bounds of the turned box, in the inner group's coordinates.
        /// </summary>
        sealed class TurnedBoundsRect : RectRenderItem
        {
            readonly TextContainer _container;

            public TurnedBoundsRect(Transform parent, TextContainer container) : base(parent)
            {
                _container = container;
            }

            public override Vector2 LocalPosition
            {
                get { return _container == null ? base.LocalPosition : base.LocalPosition + _container.GetBoundsPosition(); }
                set { base.LocalPosition = _container == null ? value : value - _container.GetBoundsPosition(); }
            }

            public override Vector2 Size
            {
                get { return _container == null ? base.Size : _container.GetBoundsSize(); }
                set { base.Size = value; }
            }
        }

        /// <summary>
        /// A group at the rotation pivot (<see cref="GetRotationPivot"/>), or, when <c>negated</c>, the group under it that moves the box back by the same amount.
        /// </summary>
        sealed class PivotGroup : GroupRenderItem
        {
            readonly TextContainer _container;
            readonly bool _negated;

            public PivotGroup(BoundingBox parent, TextContainer container, bool negated) : base(parent)
            {
                _container = container;
                _negated = negated;
            }

            Vector2 Pivot
            {
                get
                {
                    if (_container == null) return Vector2.Zero;
                    var pivot = _container.GetRotationPivot();
                    return _negated ? -pivot : pivot;
                }
            }

            public override Vector2 LocalPosition
            {
                get { return base.LocalPosition + Pivot; }
                set { base.LocalPosition = value - Pivot; }
            }
        }

        #endregion
    }
}
