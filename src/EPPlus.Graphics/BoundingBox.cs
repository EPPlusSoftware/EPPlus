using EPPlus.Graphics.Geometry;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.NetworkInformation;
using System.Text;
using System.Threading;

namespace EPPlus.Graphics
{
    public class BoundingBox : Transform
    {
        public BoundingBox() : base()
        {
        }

        public BoundingBox(double width, double height) : base(0, 0, width, height)
        {
        }
        public BoundingBox(double left, double top, double width, double height) : base(left, top, width, height)
        {
        }

        /// <summary>
        /// Y pos (min)
        /// </summary>
        public virtual double Top
        {
            get { return LocalPosition.Y; }
            set
            {
                LocalPosition = new Vector2(LocalPosition.X, value);
            }
        }
        /// <summary>
        /// X pos (min)
        /// </summary>
        public virtual double Left
        {
            get { return LocalPosition.X; }
            set
            {
                LocalPosition = new Vector2(value, LocalPosition.Y);
            }
        }

        /// <summary>
        /// If @ClampedToParent is true will not set value beyond parent
        /// </summary>
        public double Bottom
        {
            get
            {
                return LocalPosition.Y + Size.Y;
            }
        }

        /// <summary>
        /// If @ClampedToParent is true will not set value beyond parent
        /// </summary>
        public double Right
        {
            get
            {
                return LocalPosition.X + Size.X;
            }
        }
        public virtual double Width
        {
            get
            {
                return Size.X;
            }
            set
            {
                Size = new Vector2(value, Size.Y);
            }
        }
        public virtual double RotatedWidth
        {
            get
            {
                var gbb = GetGlobalBoundingbox();
                return gbb.Width;
            }
        }
        public virtual double RotatedHeight
        {
            get
            {
                var gbb = GetGlobalBoundingbox();
                return gbb.Height;
            }
        }
        public virtual double Height
        {
            get
            {
                return Size.Y;
            }
            set
            {
                Size = new Vector2(Size.X, value);
            }
        }
        public double GlobalLeft
        {
            get
            {
                return Position.X;
            }
        }
        public double GlobalTop
        {
            get
            {
                return Position.Y;
            }
        }
        public double GlobalRight => GlobalLeft + Width;

        public double GlobalBottom => GlobalTop + Height;

        public string TextAnchor { get; set; }
        //public double Rotation { get; set; }
        //public string GroupTransform = "";
        //public List<RenderItem> RenderItems { get; } = new List<RenderItem>();

        Graphics.TranformPoint _altRotationPoint = null;
        /// <summary>
        /// The translated position of this item in points
        /// Also the parent position of the group item 
        /// (This may seem strange but it ensures the the translation is seen 
        /// immediately in the global position of GroupItem without affecting local position)
        /// </summary>
        public Graphics.TranformPoint TranslationOffset = new Graphics.TranformPoint(0, 0);
        /// <summary>
        /// The point the item rotates around. Virtual so an item can compute it from other values and never go stale.
        /// </summary>
        public virtual Graphics.TranformPoint RotationPoint
        {
            get
            {
                if (_altRotationPoint == null)
                {
                    return TranslationOffset;
                }
                return _altRotationPoint;
            }
            set
            {
                _altRotationPoint = value;
            }
        }

        //public Coordinate Scale = null;

        /// <summary>
        /// The explicit <see cref="RotationPoint"/>, the same point the SVG output rotates around.
        /// The default rotation point (<see cref="TranslationOffset"/>) means the item's origin.
        /// </summary>
        protected override Vector2? GetRotationPivot()
        {
            var point = RotationPoint;
            if (point == null || ReferenceEquals(point, TranslationOffset))
            {
                return null;
            }
            return new Vector2(point.Left, point.Top);
        }

        public void SetRotationPointToCenterOfGroup(double rotation = double.NaN)
        {
            RotationPoint = new Graphics.TranformPoint(Width / 2, Height / 2);

            if (double.IsNaN(rotation) == false)
            {
                Rotation = rotation;
            }
        }
        public double GroupWidth
        {
            get
            {
                var left = Left;
                var right = Right;
                foreach (var item in ChildObjects)
                {
                    if (item is BoundingBox bb)
                    {
                        left = bb.Left > left ? bb.Left : left;
                        right = bb.Right > right ? bb.Right : right;
                    }
                }
                return right - left;
            }
        }

        //Note: This does not take negative child items into acount
        //TODO: Fix that
        public double GroupHeight
        {
            get
            {
                var top = Top;
                var bottom = Bottom;
                foreach (var item in ChildObjects)
                {
                    if (item is BoundingBox bb)
                    {
                        top = bb.Top > top ? bb.Top : top;
                        bottom = bb.Bottom > bottom ? bb.Bottom : bottom;
                    }
                }
                return bottom - top;
            }
        }

        public string UniqueKey 
        { 
            get 
            { 
                return $"{Left} {Top} {Width} {Height}";
            } 
        }

        public Vector2 CollisionCheck(BoundingBox bbCompare)
        {
            // When positive this bb intersects with bbCompare
            var distRight = GlobalRight - bbCompare.GlobalLeft;
            var distLeft = bbCompare.GlobalRight - GlobalLeft;
            var distTop = GlobalBottom - bbCompare.GlobalTop;
            var distBottom = bbCompare.GlobalBottom - GlobalTop;

            Vector2 adjustVector = Vector2.Zero;

            //Find the smallest distance to adjust 
            if (distRight > 0 || distLeft > 0 || distTop > 0 || distBottom > 0)
            {
                var minimumDist = distRight;
                adjustVector = new Vector2(-distRight, 0);

                if (distLeft < minimumDist)
                {
                    minimumDist = distLeft;
                    adjustVector = new Vector2(distLeft, 0);
                }

                if (distTop < minimumDist)
                {
                    minimumDist = distTop;
                    adjustVector = new Vector2(0, -distTop);
                }
                if (distBottom < minimumDist)
                {
                    minimumDist = distBottom;
                    adjustVector = new Vector2(0, distBottom);
                }
            }

            return adjustVector;
        }

        //We've got a huge problem.
        //Rotation breaks our terms of "top" and "left" as parental points may have rotated the item meaning we may return a "top" that is on the global bottom of the item
    }
}
