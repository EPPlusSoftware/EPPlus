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
        protected GroupRenderItem _rotationGroup;

        RectRenderItem marginGroupFill;

        RectRenderItem bgFillRect;

        public Transform Parent { get { return base.Parent; } set { var hadParent = base.Parent != null; base.Parent = value; if (hadParent) { CalculateMargin(); } } }

        public override double Left { get => base.Left; set { base.Left = value; CalculateMargin(); } }
        public override double Top { get => base.Top; set { base.Top = value; CalculateMargin(); } }

        public virtual double LeftMargin
        {
            get { return _marginGroup.Left; }
            set { _marginGroup.Left = value; CalculateMargin(); }
        }

        public double TopMargin
        {
            get { return _marginGroup.Top; }
            set { _marginGroup.Top = value; CalculateMargin(); }
        }

        double _rightMargin;
        double _bottomMargin;

        public double RightMargin
        {
            get { return _rightMargin; } 
            set { _rightMargin = value; CalculateMargin(); }
        }

        public double BottomMargin
        {
            get { return _bottomMargin; }
            set { _bottomMargin = value; CalculateMargin(); }
        }

        public virtual double InnerRotation
        {
            get
            {
                return _rotationGroup.LocalRotation;
            }
            set
            {
                _rotationGroup.LocalRotation = value;
                CalculateMargin();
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
                    CalculateMargin();
                }
            }
        }

        RectRenderItem ptOnCircle = new RectRenderItem();
        RectRenderItem rotPointDot = new RectRenderItem();

        public event PropertyChangedEventHandler? PropertyChanged;

        private void Init()
        {
            Name = "TextContainer";


            _innerGroup = new GroupRenderItem(this);
            _innerGroup.Name = "innerGroup/Position adjust";

            bgFillRect = new RectRenderItem(_innerGroup);
            //No background unless the owner sets one (e.g. ChartAxisRenderer via GetStyleBg().SetDrawingPropertiesFill).
            bgFillRect.Style.FillColor = "none";

            _rotationGroup = new GroupRenderItem(_innerGroup);
            _rotationGroup.Name = "Rotation";

            _marginGroup = new GroupRenderItem(_rotationGroup);
            _marginGroup.Name = "MarginGroup";
            marginGroupFill = new RectRenderItem(_marginGroup);
            marginGroupFill.Style.FillColor = "blue";
            //marginGroupFill.Style.FillOpacity = 0.2d;
            marginGroupFill.Style.FillOpacity = 0d;
            marginGroupFill.Name = "MarginGroupFill";
            
            ptOnCircle.Width = 2.5d;
            ptOnCircle.Height = 2.5d;
            ptOnCircle.Style.FillColor = "green";
            ptOnCircle.Style.FillOpacity = 0d;
            ptOnCircle.Parent = this;

            rotPointDot.Width = 2.5d;
            rotPointDot.Height = 2.5d;
            rotPointDot.Style.FillColor = "red";
            rotPointDot.Style.FillOpacity = 0d;
            rotPointDot.Parent = this;

            rotPointDot.Position = _marginGroup.Position;
            rotPointDot.Left -= LeftMargin;
            rotPointDot.Top -= TopMargin;
            //Center object
            rotPointDot.Left -= rotPointDot.Width / 2d;
            rotPointDot.Top -= rotPointDot.Height / 2d;



            ptOnCircle.Position = new Graphics.Geometry.Vector2(rotPointDot.Position.X, rotPointDot.Position.Y);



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

        public double GetActualHeight()
        {
            return marginGroupFill.Height;
        }

        public double GetActualWidth()
        {
            return marginGroupFill.Width;
        }

        protected void CalculateMargin()
        {
            ptOnCircle.Position = _rotationGroup.Position;

            _marginGroup.Width = TextBody.Width + RightMargin;
            _marginGroup.Height = TextBody.Height + BottomMargin;

            marginGroupFill.Width = _marginGroup.Width + LeftMargin;
            marginGroupFill.Height = _marginGroup.Height + TopMargin;


            bgFillRect.Width = marginWidth;
            bgFillRect.Height = marginHeight;

            //Fill/bounds should include the margin
            marginGroupFill.Parent = _marginGroup;
            marginGroupFill.Left = -_marginGroup.Left;
            marginGroupFill.Top = -_marginGroup.Top;

            if (_rotationAnchor == RotationAnchor.TopLeft)
            {
                rotPointDot.Position = _marginGroup.Position;
                //Center object
                rotPointDot.Left -= rotPointDot.Width / 2d;
                rotPointDot.Top -= rotPointDot.Height / 2d;


                var globalBounds = marginGroupFill.GetGlobalBoundingbox();
                bgFillRect.Left = 0;
                bgFillRect.Top = 0;
                bgFillRect.Position = new Graphics.Geometry.Vector2(globalBounds.Left, globalBounds.Top);
                

                if (globalBounds.Width > bgFillRect.Width)
                {
                    bgFillRect.Width = globalBounds.Width;
                }
                if(globalBounds.Height > bgFillRect.Height)
                {
                    bgFillRect.Height = globalBounds.Height;
                }
            }
            else if (_rotationAnchor == RotationAnchor.Middle)
            {
                //Set center of rotation
                marginGroupFill.SetRotationPointToCenterOfGroup();
                var rotationPointForlater = new Graphics.Geometry.Vector2(marginGroupFill.RotationPoint.Left, marginGroupFill.RotationPoint.Top);

                //Use the local rotation point to Calculate global rotation point for internal calculations
                var rotPointInternal = new TranformPoint(marginGroupFill.RotationPoint.Left + marginGroupFill.Position.X, marginGroupFill.RotationPoint.Top + marginGroupFill.Position.Y);
                rotPointDot.Position = rotPointInternal.Position;

                //Rotate internal rotation and parent to it
                rotPointInternal.LocalRotation = _rotationGroup.LocalRotation;
                marginGroupFill.Parent = rotPointInternal;
                //Center the fill
                marginGroupFill.Left = -marginGroupFill.Width / 2d;
                marginGroupFill.Top = - marginGroupFill.Height / 2d;
                marginGroupFill.RotationPoint = null;

                //Calculate bounds/position when rotated
                var globalBounds = marginGroupFill.GetGlobalBoundingbox();
                bgFillRect.Position = new Graphics.Geometry.Vector2(globalBounds.Left, globalBounds.Top);
                if (globalBounds.Width > bgFillRect.Width)
                {
                    bgFillRect.Width = globalBounds.Width;
                }
                if (globalBounds.Height > bgFillRect.Height)
                {
                    bgFillRect.Height = globalBounds.Height;
                }

                //Reset rotations since svg functions differently and we would prefer to rotate from textContainer
                rotPointInternal.LocalRotation = 0;
                marginGroupFill.Parent = _marginGroup;
                marginGroupFill.Left = -_marginGroup.Left;
                marginGroupFill.Top = -_marginGroup.Top;

                //Add rotation point to actual textcontainer instead
                _rotationGroup.RotationPoint = new TranformPoint(rotationPointForlater.X, rotationPointForlater.Y);
            }
        }

        private double marginWidth
        {
            get
            {
                //It does not add its own leftmargin to its width
                var prevMargin = LeftMargin;
                _marginGroup.Width += prevMargin;
                _marginGroup.Left -= prevMargin;
                var rotatedAndScaledWidth = _marginGroup.GetGlobalBoundingbox().Width;
                _marginGroup.Width -= prevMargin;
                _marginGroup.Left = prevMargin;

                return rotatedAndScaledWidth;
            }
        }

        private double marginHeight
        {
            get
            {
                //It does not add its own topMargin to its height
                var prevMargin = TopMargin;
                _marginGroup.Height += prevMargin;
                _marginGroup.Top -= prevMargin;
                var rotatedAndScaledWidth = _marginGroup.GetGlobalBoundingbox().Height;
                _marginGroup.Top = prevMargin;
                _marginGroup.Height -= prevMargin;

                return rotatedAndScaledWidth;
            }
        }

        public override double Width
        {
            get
            {
                CalculateMargin();
                return bgFillRect.Width;
            }
        }

        public override double Height
        {
            get
            {
                CalculateMargin();
                return bgFillRect.Height;
            }
        }

        public void AddText(string text)
        {
            TextBody.AddParagraph(text);
            TextBody.RecalculateParagraphs(true);
            CalculateMargin();
        }

        public void AddRichText(IRichTextFormatSimple rt)
        {
            TextBody.AddParagraph(rt);
            TextBody.RecalculateParagraphs(true);
            CalculateMargin();
        }


        //i = 0 rotation around topLeft, i = 1 rotation midPoint
        public void SetRotationAnchorInner(RotationAnchor anchor)
        {
            switch (anchor)
            {
                case RotationAnchor.TopLeft:
                    _rotationAnchor = anchor;
                    _marginGroup.RotationPoint = null;
                    rotPointDot.Position = _marginGroup.Position;
                    break;
                case RotationAnchor.Middle:
                    _rotationAnchor = anchor;
                    _marginGroup.SetRotationPointToCenterOfGroup();
                    rotPointDot.Position = _marginGroup.RotationPoint.Position;
                    break;
            }
            CalculateMargin();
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

        RectRenderItem _boxRectangle = null;

        /// <summary>
        /// The background rectangle of the text box, used for fill, border and effects.
        /// It is sized to <see cref="BoxWidth"/> x <see cref="BoxHeight"/>, sits at 0,0 in the container and rotates with it.
        /// The rectangle is created the first time this property is read.
        /// </summary>
        public RectRenderItem Rectangle
        {
            get
            {
                if (_boxRectangle == null)
                {
                    _boxRectangle = new RectRenderItem();
                    _boxRectangle.Name = "Textbox_BG";
                    //First child, so it is drawn below the text.
                    InsertChildAt(_boxRectangle, 0);
                }
                _boxRectangle.Width = BoxWidth;
                _boxRectangle.Height = BoxHeight;
                return _boxRectangle;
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
                return LeftMargin + (TextBody?.Width ?? 0D) + RightMargin + TextBody.Left;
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
                return TopMargin + (TextBody?.Height ?? 0d) + BottomMargin + TextBody.Top;
            }
        }

        /// <summary>
        /// Gets the width of the text box after the container's <see cref="Transform.Rotation"/> is applied.
        /// </summary>
        /// <returns>The rotated width</returns>
        public double GetRotatedBoxWidth()
        {
            return BoxWidth * Math.Abs(Math.Cos(MathHelper.Radians(Rotation))) + BoxHeight * Math.Abs(Math.Sin(MathHelper.Radians(Rotation)));
        }

        /// <summary>
        /// Gets the height of the text box after the container's <see cref="Transform.Rotation"/> is applied.
        /// </summary>
        /// <returns>The rotated height</returns>
        public double GetRotatedBoxHeight()
        {
            return BoxWidth * Math.Abs(Math.Sin(MathHelper.Radians(Rotation))) + BoxHeight * Math.Abs(Math.Cos(MathHelper.Radians(Rotation)));
        }

        /// <summary>
        /// Sets the container's rotation point to the centre of the unrotated text box.
        /// </summary>
        public void CenterRotationPointOuter()
        {
            var width = BoxWidth;
            var height = BoxHeight;
            //Set the size directly. Width and Height are overridden to return the rotated bounds,
            //so SetRotationPointToCenterOfGroup would not give the centre of the box.
            base.Width = width;
            base.Height = height;
            RotationPoint = new TranformPoint(width / 2, height / 2);
        }

        /// <summary>
        /// Sizes the container and the background <see cref="Rectangle"/> to the text box and applies auto size on the text body.
        /// </summary>
        public void PrepareForRender()
        {
            base.Width = BoxWidth;
            base.Height = BoxHeight;
            TextAnchor = eTextAnchor.Start.ToEnumString();

            var rect = Rectangle;
            rect.Top = 0;
            rect.Left = 0;

            if (TextBody.AutoSize)
            {
                TextBody.ApplyAutoSize();
            }

            rect.Width = BoxWidth;
            rect.Height = BoxHeight;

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
    }
}
