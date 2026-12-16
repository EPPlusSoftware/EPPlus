using EPPlus.DrawingRenderer.RenderItems.SvgItem;
using EPPlus.Fonts.OpenType;
using EPPlus.Graphics;
using EPPlus.Fonts.OpenType.Integration.DataHolders;
using EPPlus.DrawingRenderer.Utils;
using EPPlus.Export.ImageRenderer.RenderItems.SvgItem;
using System.ComponentModel;

namespace EPPlus.DrawingRenderer.RenderItems.Textbox
{
    public enum RotationAnchor
    {
        TopLeft = 1,
        Middle = 2
    }

    public class TextContainer : GroupRenderItem, INotifyPropertyChanged
    {
        RenderContext? _renderContext = null;

        private RotationAnchor _rotationAnchor = RotationAnchor.TopLeft;

        public TextContainer(BoundingBox parent, RenderContext context) : base(parent)
        {
            _renderContext = context;
            Init();
        }

        public TextContainer(BoundingBox parent) : base(parent)
        {
            Init();
            TextBody = new SvgTextBodyRenderItem(_renderContext, _marginGroup, true);
            TextBody.MaxWidth = Parent.Size.X;
            TextBody.MaxHeight = Parent.Size.Y;
        }

        protected RenderTextBody _textBody;

        public virtual RenderTextBody TextBody
        {
            get { return _textBody; }
            set
            {
                _textBody = (SvgTextBodyRenderItem)value;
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
        //that depends on it is computed when it is read (see the "Live parts" region).

        public virtual double LeftMargin
        {
            get { return _marginGroup.Left; }
            set { _marginGroup.Left = value; }
        }

        public double TopMargin
        {
            get { return _marginGroup.Top; }
            set { _marginGroup.Top = value; }
        }

        public double RightMargin { get; set; }

        public double BottomMargin { get; set; }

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

        public event PropertyChangedEventHandler? PropertyChanged;

        private void Init()
        {
            Name = "TextContainer";


            _innerGroup = new GroupRenderItem(this);
            _innerGroup.Name = "innerGroup/Position adjust";

            //The parts below compute their position or size when read (see LiveRect and LiveGroup), so they are never stale.

            //The axis-aligned bounds of the turned box. Only filled when the owner asks for it
            //(e.g. ChartAxisRenderer via GetStyleBg().SetDrawingPropertiesFill).
            bgFillRect = new LiveRect(_innerGroup, GetBoundsPosition, GetBoundsSize);
            bgFillRect.Style.FillColor = "none";

            //A Transform turns around its own origin, so InnerRotation is held by a group placed at the rotation point,
            //and the group under it moves the box back by the same amount. Unrotated, the box is where it would be without the pivot.
            _rotationGroup = new LiveGroup(_innerGroup, GetRotationPivot);
            _rotationGroup.Name = "Rotation";
            _pivotOffsetGroup = new LiveGroup(_rotationGroup, () => Graphics.Geometry.Vector2.Zero - GetRotationPivot());
            _pivotOffsetGroup.Name = "RotationOffset";

            //The fill covers the whole text box (margins included) and is the text box background (see Rectangle).
            //It is the first child of the offset group, at 0,0: it is drawn below the text, turns with both
            //Rotation and InnerRotation, and its local Left/Top/Right/Bottom are those of the box.
            //BoxWidth/BoxHeight read the margins from the margin group, which is created next.
            marginGroupFill = new LiveRect(_pivotOffsetGroup, null,
                () => _marginGroup == null ? Graphics.Geometry.Vector2.Zero : new Graphics.Geometry.Vector2(BoxWidth, BoxHeight));
            marginGroupFill.Style.FillColor = "blue";
            marginGroupFill.Style.FillOpacity = 0d;
            marginGroupFill.Name = "MarginGroupFill";

            //The left and top margins are its position.
            _marginGroup = new GroupRenderItem(_pivotOffsetGroup);
            _marginGroup.Name = "MarginGroup";

            if (_renderContext == null)
            {
                var engine = new OpenTypeFontEngine(x =>
                {
                    x.SearchSystemDirectories = true;
                });
                _renderContext = new RenderContext(() => engine);
            }
        }

        /// <summary>
        /// The point InnerRotation turns the box around, relative to where the box starts:
        /// <see cref="BoxCenter"/> with <see cref="RotationAnchor.Middle"/>, 0,0 with <see cref="RotationAnchor.TopLeft"/>.
        /// </summary>
        Graphics.Geometry.Vector2 GetRotationPivot()
        {
            if (_rotationAnchor == RotationAnchor.Middle && _marginGroup != null)
            {
                return BoxCenter;
            }
            return Graphics.Geometry.Vector2.Zero;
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
            var p0 = new Graphics.Geometry.Vector2(0, 0) * toInnerGroup;
            var p1 = new Graphics.Geometry.Vector2(size.X, 0) * toInnerGroup;
            var p2 = new Graphics.Geometry.Vector2(0, size.Y) * toInnerGroup;
            var p3 = new Graphics.Geometry.Vector2(size.X, size.Y) * toInnerGroup;
            return new Rect(
                Math.Min(Math.Min(p0.X, p1.X), Math.Min(p2.X, p3.X)),
                Math.Min(Math.Min(p0.Y, p1.Y), Math.Min(p2.Y, p3.Y)),
                Math.Max(Math.Max(p0.X, p1.X), Math.Max(p2.X, p3.X)),
                Math.Max(Math.Max(p0.Y, p1.Y), Math.Max(p2.Y, p3.Y)));
        }

        Graphics.Geometry.Vector2 GetBoundsPosition()
        {
            var bounds = GetBoundsInInnerGroup();
            return new Graphics.Geometry.Vector2(bounds.Left, bounds.Top);
        }

        Graphics.Geometry.Vector2 GetBoundsSize()
        {
            var bounds = GetBoundsInInnerGroup();
            return new Graphics.Geometry.Vector2(bounds.Width, bounds.Height);
        }

        /// <summary>
        /// The width of the turned box's axis-aligned bounds in world coordinates, so the container's own Rotation is included.
        /// Use <see cref="BoxWidth"/> for the unrotated width.
        /// </summary>
        public override double Width
        {
            get
            {
                return GetRotatedBoxWidth();
            }
        }

        /// <summary>
        /// The height of the turned box's axis-aligned bounds in world coordinates, so the container's own Rotation is included.
        /// Use <see cref="BoxHeight"/> for the unrotated height.
        /// </summary>
        public override double Height
        {
            get
            {
                return GetRotatedBoxHeight();
            }
        }

        public void AddText(string text)
        {
            TextBody.AddParagraph(text);
            TextBody.RecalculateParagraphs(true);
        }

        public void AddRichText(IRichTextFormatSimple rt)
        {
            TextBody.AddParagraph(rt);
            TextBody.RecalculateParagraphs(true);
        }


        /// <summary>
        /// Sets the point <see cref="InnerRotation"/> turns the text box (text and <see cref="Rectangle"/>) around.
        /// <see cref="RotationAnchor.Middle"/> is the centre of the box, <see cref="BoxCenter"/>.
        /// <see cref="Transform.Rotation"/> (the whole container) always turns around the container's top-left corner.
        /// </summary>
        public void SetRotationAnchorInner(RotationAnchor anchor)
        {
            //The pivot and offset groups read the anchor every time their position is read, so nothing else is stored.
            _rotationAnchor = anchor;
        }

        public void AlignLeftWithXPos()
        {
            Rect bounds = bgFillRect.GetGlobalBoundingbox();

            var positionX = _innerGroup.Position.X;

            if (positionX > bounds.Left)
            {
                var dist = positionX - bounds.Left;
                _innerGroup.Position = new Graphics.Geometry.Vector2(positionX + dist, _innerGroup.Position.Y);
            }
            else
            {
                var dist = bounds.Left - positionX;
                _innerGroup.Position = new Graphics.Geometry.Vector2(positionX - dist, _innerGroup.Position.Y);
            }
        }

        public void AlignTopWithYPos()
        {
            Rect bounds = bgFillRect.GetGlobalBoundingbox();
            //if (_rotationAnchor == RotationAnchor.Middle)
            //{
            //    var rotPointInternal = new TranformPoint(marginGroupFill.RotationPoint.Left + marginGroupFill.Position.X, marginGroupFill.RotationPoint.Top + marginGroupFill.Position.Y);
            //    rotPointInternal.LocalRotation = _rotationGroup.LocalRotation;
            //    marginGroupFill.Parent = rotPointInternal;
            //    bounds = marginGroupFill.GetGlobalBoundingbox();
            //    marginGroupFill.Parent = _marginGroup;
            //}
            //else
            //{
            //    bounds = marginGroupFill.GetGlobalBoundingbox();
            //}

            var positionY = _innerGroup.Position.Y;

            if(positionY > bounds.Top)
            {
                var dist = positionY - bounds.Top;
                _innerGroup.Position = new Graphics.Geometry.Vector2(_innerGroup.Position.X, positionY + dist);
            }
            else
            {
                var dist = bounds.Top - positionY;
                _innerGroup.Position = new Graphics.Geometry.Vector2(_innerGroup.Position.X, positionY - dist);
            }
        }

        public void AlignBottomWithYPos()
        {
            var bounds = marginGroupFill.GetGlobalBoundingbox();
            var positionY = Position.Y;

            if (positionY > bounds.Bottom)
            {
                var dist = positionY - bounds.Bottom;
                _innerGroup.Position = new Graphics.Geometry.Vector2(_innerGroup.Position.X, _innerGroup.Position.Y + dist);
            }
            else
            {
                var dist = bounds.Bottom - positionY;
                _innerGroup.Position = new Graphics.Geometry.Vector2(_innerGroup.Position.X, _innerGroup.Position.Y - dist);
            }
        }

        public RenderItemStyle GetStyleBg()
        {
            return bgFillRect.Style;
        }

        #region Text box layout
        //These members carry over the behaviour of the removed RenderTextbox class.
        //Nothing here is used unless a caller asks for it, so containers that do not
        //use them (e.g. axis labels) render exactly as before.

        bool _rectangleInUse = false;

        /// <summary>
        /// The background rectangle of the text box, used for fill, border and effects.
        /// It is sized to <see cref="BoxWidth"/> x <see cref="BoxHeight"/>, sits at 0,0 where the box starts
        /// and turns with both <see cref="Transform.Rotation"/> and <see cref="InnerRotation"/>.
        /// It is the always-present margin fill. Reading it switches it on (see <see cref="UseRectangle"/>),
        /// so containers that never read it and are not prepared with <see cref="PrepareForRender"/> (e.g. axis labels)
        /// keep the invisible helper fill.
        /// </summary>
        public RectRenderItem Rectangle
        {
            get
            {
                UseRectangle();
                //No sizing needed: the fill's size is always BoxWidth x BoxHeight.
                return marginGroupFill;
            }
        }

        /// <summary>
        /// Switches the background rectangle on: the margin fill gets the name "Textbox_BG" and the style a new rectangle gets.
        /// Only the first call changes anything, so a style set on <see cref="Rectangle"/> afterwards is kept.
        /// </summary>
        void UseRectangle()
        {
            if (_rectangleInUse)
            {
                return;
            }
            _rectangleInUse = true;
            marginGroupFill.Name = "Textbox_BG";
            //The helper fill is blue at opacity 0. Use the style a new rectangle gets instead,
            //or pattern and picture fills, which do not set the opacity, would stay invisible.
            var defaults = new RenderItemStyle();
            marginGroupFill.Style.FillColor = defaults.FillColor;
            marginGroupFill.Style.FillOpacity = defaults.FillOpacity;
        }

        /// <summary>
        /// The centre of the unrotated text box, relative to where the box starts.
        /// It is the rotation point used by <see cref="SetRotationAnchorInner(RotationAnchor)"/> with <see cref="RotationAnchor.Middle"/>.
        /// </summary>
        public Graphics.Geometry.Vector2 BoxCenter
        {
            get
            {
                return new Graphics.Geometry.Vector2(BoxWidth / 2d, BoxHeight / 2d);
            }
        }

        /// <summary>
        /// The unrotated width of the text box: the margins plus the text body.
        /// Unlike <see cref="Width"/> it does not include rotation.
        /// </summary>
        public double BoxWidth
        {
            get
            {
                return LeftMargin + (TextBody?.Width ?? 0D) + RightMargin + (TextBody?.Left ?? 0D);
            }
        }

        /// <summary>
        /// The unrotated height of the text box: the margins plus the text body.
        /// Unlike <see cref="Height"/> it does not include rotation.
        /// </summary>
        public double BoxHeight
        {
            get
            {
                return TopMargin + (TextBody?.Height ?? 0d) + BottomMargin + (TextBody?.Top ?? 0d);
            }
        }

        /// <summary>
        /// Gets the width of the text box after the container's <see cref="Transform.Rotation"/> and <see cref="InnerRotation"/> are applied.
        /// It is the width of the box fill's global bounding box, so it also includes any scaling of the parents.
        /// </summary>
        /// <returns>The rotated width</returns>
        public double GetRotatedBoxWidth()
        {
            return marginGroupFill.GetGlobalBoundingbox().Width;
        }

        /// <summary>
        /// Gets the height of the text box after the container's <see cref="Transform.Rotation"/> and <see cref="InnerRotation"/> are applied.
        /// It is the height of the box fill's global bounding box, so it also includes any scaling of the parents.
        /// </summary>
        /// <returns>The rotated height</returns>
        public double GetRotatedBoxHeight()
        {
            return marginGroupFill.GetGlobalBoundingbox().Height;
        }

        /// <summary>
        /// Sizes the container and the background <see cref="Rectangle"/> to the text box and applies auto size on the text body.
        /// </summary>
        public void PrepareForRender()
        {
            base.Width = BoxWidth;
            base.Height = BoxHeight;
            TextAnchor = eTextAnchor.Start.ToEnumString();

            //Switches the background on. Its size follows the text body, so auto size needs no resizing afterwards.
            UseRectangle();

            if (TextBody.AutoSize)
            {
                TextBody.ApplyAutoSize();
            }

            ChildObjects.Add(new TitleRenderItem("TextBox group"));
            _marginGroup.AddChildItem(new TitleRenderItem("TextBox Margin Group"));
        }

        /// <summary>
        /// Prepares the text box for rendering and adds the container to <paramref name="renderItems"/>.
        /// </summary>
        /// <param name="renderItems">The list to add the container to</param>
        public void AppendRenderItems(List<Transform> renderItems)
        {
            PrepareForRender();
            renderItems.Add(this);
        }
        #endregion

        #region Live parts
        /// <summary>
        /// A rectangle whose position and size are computed when read.
        /// The position function is added to the stored position; the size function replaces the stored size.
        /// A null function keeps the stored value.
        /// </summary>
        sealed class LiveRect : RectRenderItem
        {
            readonly Func<Graphics.Geometry.Vector2> _positionOffset;
            readonly Func<Graphics.Geometry.Vector2> _size;

            public LiveRect(Transform parent, Func<Graphics.Geometry.Vector2> positionOffset, Func<Graphics.Geometry.Vector2> size) : base(parent)
            {
                _positionOffset = positionOffset;
                _size = size;
            }

            public override Graphics.Geometry.Vector2 LocalPosition
            {
                //The functions are null while the base constructor runs.
                get { return _positionOffset == null ? base.LocalPosition : base.LocalPosition + _positionOffset(); }
                set { base.LocalPosition = _positionOffset == null ? value : value - _positionOffset(); }
            }

            public override Graphics.Geometry.Vector2 Size
            {
                get { return _size == null ? base.Size : _size(); }
                set { base.Size = value; }
            }
        }

        /// <summary>
        /// A group whose position is computed when read: the function is added to the stored position.
        /// </summary>
        sealed class LiveGroup : GroupRenderItem
        {
            readonly Func<Graphics.Geometry.Vector2> _positionOffset;

            public LiveGroup(BoundingBox parent, Func<Graphics.Geometry.Vector2> positionOffset) : base(parent)
            {
                _positionOffset = positionOffset;
            }

            public override Graphics.Geometry.Vector2 LocalPosition
            {
                //The function is null while the base constructor runs.
                get { return _positionOffset == null ? base.LocalPosition : base.LocalPosition + _positionOffset(); }
                set { base.LocalPosition = _positionOffset == null ? value : value - _positionOffset(); }
            }
        }
        #endregion
    }
}
