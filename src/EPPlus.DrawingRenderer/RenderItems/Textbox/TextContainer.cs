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

        //Currently there MUST be a parent or everything will nullref
        //public TextContainer()
        //{
        //    init();
        //}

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

        public TextContainer(BoundingBox parent, double rotation) : base(parent, rotation)
        {
            Init();
        }

        //Currently there MUST be a parent or everything will nullref
        //public TextContainer(double localXPos, double localYPos) : base(localXPos, localYPos)
        //{
        //    init();
        //}

        public TextContainer(BoundingBox parent, double rotation, Transform rotationPoint = null) : base(parent, rotation, rotationPoint)
        {
            Init();
        }

        /// <summary>
        /// Lock this container at a certain point Y the top of a rotated object will always be placed at this Y no matter the rotation
        /// If == double.NaN no locking/adjustment is done. No locking is default
        /// </summary>
        double TopPositionLock = double.NaN;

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
        //The rotation point: a Transform at the pivot that holds InnerRotation (see RotationPivotGroup).
        protected GroupRenderItem _rotationGroup;
        //Moves the box back from the pivot, so the box starts at the pivot group's parent origin (see PivotOffsetGroup).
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

        //Invisible debug markers: the origin of the rotation group and the rotation point.
        RectRenderItem ptOnCircle;
        RectRenderItem rotPointDot;

        public event PropertyChangedEventHandler? PropertyChanged;

        private void Init()
        {
            Name = "TextContainer";


            _innerGroup = new GroupRenderItem(this);
            _innerGroup.Name = "innerGroup/Position adjust";

            //The axis-aligned bounds of the turned box, live (see GetBoundsLocalPosition/GetBoundsSize).
            bgFillRect = new LiveRect(_innerGroup, GetBoundsLocalPosition, GetBoundsSize);
            //No background unless the owner sets one (e.g. ChartAxisRenderer via GetStyleBg().SetDrawingPropertiesFill).
            bgFillRect.Style.FillColor = "none";

            //A Transform turns around its own origin, so InnerRotation is held by a group placed at the rotation point.
            //Its position is live: the box centre with the Middle anchor, 0,0 with TopLeft (see RotationPivotGroup).
            _rotationGroup = new RotationPivotGroup(this, _innerGroup);
            _rotationGroup.Name = "Rotation";

            //Its position is live: minus the rotation point, so unrotated the box is exactly where it would be without the pivot.
            _pivotOffsetGroup = new PivotOffsetGroup(this, _rotationGroup);
            _pivotOffsetGroup.Name = "RotationOffset";

            //The fill covers the whole text box (margins included) and is the text box background (see Rectangle).
            //It is the first child of the offset group, at 0,0: it is drawn below the text, turns with both
            //Rotation and InnerRotation, and its local Left/Top/Right/Bottom are those of the box.
            //Its size is live: always BoxWidth x BoxHeight (see BoxFillRect).
            marginGroupFill = new BoxFillRect(this, _pivotOffsetGroup);
            marginGroupFill.Style.FillColor = "blue";
            //marginGroupFill.Style.FillOpacity = 0.2d;
            marginGroupFill.Style.FillOpacity = 0d;
            marginGroupFill.Name = "MarginGroupFill";

            //Its size is live: the text body plus the right and bottom margins (see BoxMarginGroup).
            _marginGroup = new BoxMarginGroup(this, _pivotOffsetGroup);
            _marginGroup.Name = "MarginGroup";
            
            ptOnCircle = new LiveRect(this, GetRotationOriginMarkerPosition, null);
            ptOnCircle.Width = 2.5d;
            ptOnCircle.Height = 2.5d;
            ptOnCircle.Style.FillColor = "green";
            ptOnCircle.Style.FillOpacity = 0d;

            rotPointDot = new LiveRect(this, GetRotationPointMarkerPosition, null);
            rotPointDot.Width = 2.5d;
            rotPointDot.Height = 2.5d;
            rotPointDot.Style.FillColor = "red";
            rotPointDot.Style.FillOpacity = 0d;

            if (_renderContext == null)
            {
                var engine = new OpenTypeFontEngine(x =>
                {
                    x.SearchSystemDirectories = true;
                });
                _renderContext = new RenderContext(() => engine);
            }
        }

        void SetTxtBodyMaxSize(double height, double width)
        {
            TextBody.MaxHeight = height;
            TextBody.MaxWidth = width;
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
        /// All four corners are mapped, so the bounds are right whatever the parents of the container do.
        /// </summary>
        Rect GetBoundsInInnerGroup()
        {
            var size = marginGroupFill.Size;
            var corners = new[]
            {
                new Graphics.Geometry.Vector2(0, 0),
                new Graphics.Geometry.Vector2(size.X, 0),
                new Graphics.Geometry.Vector2(0, size.Y),
                new Graphics.Geometry.Vector2(size.X, size.Y)
            };
            double minX = double.MaxValue, minY = double.MaxValue, maxX = double.MinValue, maxY = double.MinValue;
            foreach (var corner in corners)
            {
                var p = _innerGroup.TransformPointToLocal(marginGroupFill.TransformPointToWorld(corner));
                minX = Math.Min(minX, p.X);
                minY = Math.Min(minY, p.Y);
                maxX = Math.Max(maxX, p.X);
                maxY = Math.Max(maxY, p.Y);
            }
            return new Rect(minX, minY, maxX, maxY);
        }

        Graphics.Geometry.Vector2 GetBoundsLocalPosition()
        {
            if (marginGroupFill == null || _innerGroup == null)
            {
                return Graphics.Geometry.Vector2.Zero;
            }
            var bounds = GetBoundsInInnerGroup();
            return new Graphics.Geometry.Vector2(bounds.Left, bounds.Top);
        }

        Graphics.Geometry.Vector2 GetBoundsSize()
        {
            if (marginGroupFill == null || _innerGroup == null)
            {
                return Graphics.Geometry.Vector2.Zero;
            }
            var bounds = GetBoundsInInnerGroup();
            return new Graphics.Geometry.Vector2(bounds.Width, bounds.Height);
        }

        /// <summary>
        /// Where the box starts before it is turned, in the container's coordinates.
        /// </summary>
        Graphics.Geometry.Vector2 GetRotationOriginMarkerPosition()
        {
            if (_innerGroup == null || _rotationGroup == null || _pivotOffsetGroup == null)
            {
                return Graphics.Geometry.Vector2.Zero;
            }
            return TransformPointToLocal(_innerGroup.TransformPointToWorld(_rotationGroup.LocalPosition + _pivotOffsetGroup.LocalPosition));
        }

        /// <summary>
        /// The rotation point, in the container's coordinates. With the top-left anchor the marker is centred on the margin group's corner.
        /// </summary>
        Graphics.Geometry.Vector2 GetRotationPointMarkerPosition()
        {
            if (_rotationGroup == null || _marginGroup == null || rotPointDot == null)
            {
                return Graphics.Geometry.Vector2.Zero;
            }
            if (_rotationAnchor == RotationAnchor.Middle)
            {
                //The rotation group is the rotation point.
                return TransformPointToLocal(_rotationGroup.Position);
            }
            var corner = TransformPointToLocal(_marginGroup.Position);
            return new Graphics.Geometry.Vector2(corner.X - rotPointDot.Width / 2d, corner.Y - rotPointDot.Height / 2d);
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
        //These parts compute their size or position from the text box every time they are read,
        //so they can never be stale. Writes are kept but not used while the text box can answer.

        /// <summary>
        /// A rectangle whose position (relative to its parent) and size are computed when read.
        /// A null function keeps the stored value.
        /// </summary>
        sealed class LiveRect : RectRenderItem
        {
            readonly Func<Graphics.Geometry.Vector2> _localPosition;
            readonly Func<Graphics.Geometry.Vector2> _size;

            public LiveRect(Transform parent, Func<Graphics.Geometry.Vector2> localPosition, Func<Graphics.Geometry.Vector2> size) : base(parent)
            {
                _localPosition = localPosition;
                _size = size;
            }

            public override Graphics.Geometry.Vector2 LocalPosition
            {
                get
                {
                    //Null while the base constructor runs.
                    return _localPosition == null ? base.LocalPosition : _localPosition();
                }
                set
                {
                    base.LocalPosition = value;
                }
            }

            public override Graphics.Geometry.Vector2 Size
            {
                get
                {
                    return _size == null ? base.Size : _size();
                }
                set
                {
                    base.Size = value;
                }
            }
        }

        /// <summary>
        /// The margin fill. Its size is always <see cref="BoxWidth"/> x <see cref="BoxHeight"/>.
        /// </summary>
        sealed class BoxFillRect : RectRenderItem
        {
            readonly TextContainer _owner;

            public BoxFillRect(TextContainer owner, Transform parent) : base(parent)
            {
                _owner = owner;
            }

            public override Graphics.Geometry.Vector2 Size
            {
                get
                {
                    //Null while the base constructor runs and while the container is being initialised.
                    if (_owner?._marginGroup == null)
                    {
                        return base.Size;
                    }
                    return new Graphics.Geometry.Vector2(_owner.BoxWidth, _owner.BoxHeight);
                }
                set
                {
                    base.Size = value;
                }
            }
        }

        /// <summary>
        /// The margin group. Its size is always the text body plus the right and bottom margins.
        /// The left and top margins are its position.
        /// </summary>
        sealed class BoxMarginGroup : GroupRenderItem
        {
            readonly TextContainer _owner;

            public BoxMarginGroup(TextContainer owner, BoundingBox parent) : base(parent)
            {
                _owner = owner;
            }

            public override Graphics.Geometry.Vector2 Size
            {
                get
                {
                    var body = _owner?.TextBody;
                    if (body == null)
                    {
                        return base.Size;
                    }
                    return new Graphics.Geometry.Vector2(body.Width + _owner.RightMargin, body.Height + _owner.BottomMargin);
                }
                set
                {
                    base.Size = value;
                }
            }
        }

        /// <summary>
        /// The rotation group. It is placed at the rotation point and holds InnerRotation, so the box turns around that point.
        /// </summary>
        sealed class RotationPivotGroup : GroupRenderItem
        {
            readonly TextContainer _owner;

            public RotationPivotGroup(TextContainer owner, BoundingBox parent) : base(parent)
            {
                _owner = owner;
            }

            public override Graphics.Geometry.Vector2 LocalPosition
            {
                get
                {
                    //Null while the base constructor runs.
                    return _owner == null ? base.LocalPosition : base.LocalPosition + _owner.GetRotationPivot();
                }
                set
                {
                    base.LocalPosition = value - (_owner == null ? Graphics.Geometry.Vector2.Zero : _owner.GetRotationPivot());
                }
            }
        }

        /// <summary>
        /// The child of the rotation group that moves the box back by the rotation point, so the box starts where the rotation group's parent starts.
        /// </summary>
        sealed class PivotOffsetGroup : GroupRenderItem
        {
            readonly TextContainer _owner;

            public PivotOffsetGroup(TextContainer owner, BoundingBox parent) : base(parent)
            {
                _owner = owner;
            }

            public override Graphics.Geometry.Vector2 LocalPosition
            {
                get
                {
                    if (_owner == null)
                    {
                        return base.LocalPosition;
                    }
                    var pivot = _owner.GetRotationPivot();
                    return new Graphics.Geometry.Vector2(base.LocalPosition.X - pivot.X, base.LocalPosition.Y - pivot.Y);
                }
                set
                {
                    var pivot = _owner == null ? Graphics.Geometry.Vector2.Zero : _owner.GetRotationPivot();
                    base.LocalPosition = new Graphics.Geometry.Vector2(value.X + pivot.X, value.Y + pivot.Y);
                }
            }
        }
        #endregion
    }
}
