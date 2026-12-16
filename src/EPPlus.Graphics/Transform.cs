/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  27/11/2025         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using EPPlus.Graphics.Geometry;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net.NetworkInformation;

namespace EPPlus.Graphics
{
    public class Transform
    {
        public string Name;

        /// <summary>
        /// The position relative to the parent. Virtual so an item can compute its position from other values and never go stale.
        /// </summary>
        public virtual Vector2 LocalPosition { get; set; } = Vector2.Zero;

        public Vector2 GetWorldCoordinates()
        {
            return TransformPointToWorld(Vector2.Zero);
        }

        public void SetLocalPositionWithWorldCoordinates(Vector2 worldPosCoords)
        {
            if (Parent == null)
            {
                LocalPosition = worldPosCoords;
            }
            else
            {
                LocalPosition = worldPosCoords * Parent.GetWorldMatrix().Inverse();
            }
        }

        /// <summary>
        /// Gets a copied vector of the local position in world coordinates
        /// Sets the local position variable using a vector2 in world coordinates
        /// </summary>
        public Vector2 Position
        {
            get
            {
                return TransformPointToWorld(Vector2.Zero);
            }
            set
            {
                if (Parent == null)
                {
                    LocalPosition = value;
                }
                else
                {
                    LocalPosition = value * Parent.GetWorldMatrix().Inverse();
                }
            }
        }

    //public Vector2 Position
    //{
    //    get
    //    {
    //        if (Parent == null)
    //        {
    //            return LocalPosition;
    //        }
    //        else
    //        {
    //           return TransformPointToWorld(Vector2.Zero);
    //        }
    //    }
    //    set
    //    {
    //        if (Parent == null)
    //        {
    //            LocalPosition = value;
    //        }
    //        else
    //        {
    //            LocalPosition = value * Parent.GetWorldMatrix().Inverse();
    //        }
    //    }
    //}


    public Vector2 LocalScale { get; set; } = Vector2.One;

        public Vector2 Scale
        {
            get
            {
                if (Parent == null)
                    return LocalScale;
                else
                    return Parent.Scale * LocalScale;
            }
            set
            {
                if (Parent == null)
                {
                    LocalScale = value;
                }
                else
                {
                    LocalScale = value / Parent.Scale;
                }
            }
        }

        public double LocalRotationRadians => LocalRotation * System.Math.PI / 180.0;

        private double localRotationDegrees = 0;

        /// <summary>
        /// Local rotation
        /// </summary>
        public double LocalRotation
        {
            get
            {
                return localRotationDegrees;
            }
            set
            {
                localRotationDegrees = value;
            }
        }

        public double RotationRadians => Rotation * System.Math.PI / 180.0;

        /// <summary>
        /// The global AKA Total applied rotation
        /// </summary>
        public double Rotation
        {
            get
            {
                return Parent != null ? Parent.Rotation + LocalRotation : LocalRotation;
            }
            set
            {
                if (Parent != null)
                    LocalRotation = value - Parent.Rotation;
                else
                    LocalRotation = value;
            }
        }

        /// <summary>
        /// The size of the item. Virtual so an item can compute its size from other values and never go stale.
        /// </summary>
        public virtual Vector2 Size { get; set; } = Vector2.Zero;

        public int Z { get; set; } = 0;

        private Transform _parent = null;
        public Transform Parent
        {
            get
            {
                return _parent;
            }
            set
            {
                if (_parent == value) return;
                if (_parent != null)
                {
                    _parent.RemoveChild(this);
                }
                if (value != null)
                {
                    value.AddChild(this);
                }
                else
                {
                    _parent = null;
                }
            }
        }

        private List<Transform> _childObjects = null;
        public List<Transform> ChildObjects
        {
            get
            {
                if (_childObjects == null)
                {
                    _childObjects = new List<Transform>();
                }
                return _childObjects;
            }
            set
            {
                if (_childObjects == null)
                {
                    _childObjects = new List<Transform>();
                }
            }
        }

        public Transform() { }

        public Transform(Vector2 position, Vector2 size)
            : this(position, size, Vector2.One, 0d, null) { }

        public Transform(Vector2 position, Vector2 size, Vector2 scale)
            : this(position, size, scale, 0d, null) { }

        public Transform(Vector2 position, Vector2 size, Vector2 scale, double rotation)
            : this(position, size, scale, rotation, null) { }

        public Transform(Vector2 position, Vector2 size, Transform parent)
            : this(position, size, Vector2.One, 0d, parent) { }

        public Transform(Vector2 position, Vector2 size, Vector2 scale, Transform parent)
            : this(position, size, scale, 0d, parent) { }

        public Transform(Vector2 position, Vector2 size, Vector2 scale, double rotation, Transform parent)
        {
            Position = position;
            Size = size;
            Scale = scale;
            Rotation = rotation;
            Parent = parent;
            ChildObjects = null;
        }

        public Transform(double x, double y, double width, double height, double scaleX = 1, double scaleY = 1, double rotation = 0, Transform parent = null)
        {
            Position = new Vector2(x, y);
            Size = new Vector2(width, height);
            Scale = new Vector2(scaleX, scaleY);
            Rotation = rotation;
            Parent = parent;
            ChildObjects = null;
        }
        public Transform AddChild(Transform child)
        {
            Vector2 worldPos;
            if(child.Parent != null)
            {
                worldPos = child.Position;
                child.Parent.RemoveChild(child);
                var parentInverse = GetWorldMatrix().Inverse();
                child.LocalPosition = worldPos * parentInverse;
            }
            if (!ChildObjects.Contains(child))
            {
                ChildObjects.Add(child);
            }
            child._parent = this;
            return child;
        }
        public Transform InsertChildAt(Transform child, int at)
        {
            Vector2 worldPos;
            if (child.Parent != null)
            {
                worldPos = child.Position;
                child.Parent.RemoveChild(child);
                var parentInverse = GetWorldMatrix().Inverse();
                child.LocalPosition = worldPos * parentInverse;
            }
            if (!ChildObjects.Contains(child))
            {
                ChildObjects.Insert(at, child);
            }
            child._parent = this;
            return child;
        }

        public void RemoveChild(Transform child)
        {
            if (child == null) return;
            if(ChildObjects.Remove(child))
            {
                child._parent = null;
            }
        }

        public void Translate(Vector2 offset)
        {
            LocalPosition += offset;
        }
        public void Translate(double x, double y)
        {
            Translate(new Vector2(x, y));
        }

        public Vector2 TransformPointToLocal(Vector2 point)
        {
            return point * GetWorldMatrix().Inverse();
        }

        public Vector2 TransformPointToWorld(Vector2 point)
        {
            return point * GetWorldMatrix();
        }

        /// <summary>
        /// The point <see cref="LocalRotation"/> turns the item around, in the item's own coordinates (before its translation),
        /// or null to turn it around its origin.
        /// </summary>
        protected virtual Vector2? GetRotationPivot()
        {
            return null;
        }

        public Matrix3x3 GetLocalMatrix()
        {
            var scale = Matrix3x3.Scaling(LocalScale.X, LocalScale.Y);
            var rotation = Matrix3x3.Rotation(LocalRotation);
            if (LocalRotation != 0)
            {
                //Turn around the pivot, as the SVG transform rotate(angle, x, y) does: move the pivot to the origin, rotate, move it back.
                var pivot = GetRotationPivot();
                if (pivot.HasValue)
                {
                    rotation = Matrix3x3.Translation(-pivot.Value.X, -pivot.Value.Y) * rotation * Matrix3x3.Translation(pivot.Value.X, pivot.Value.Y);
                }
            }
            var translation = Matrix3x3.Translation(LocalPosition.X, LocalPosition.Y);
            return scale * rotation * translation;
        }

        public Matrix3x3 GetWorldMatrix()
        {
            return Parent != null ? GetLocalMatrix() * Parent.GetWorldMatrix() : GetLocalMatrix();
        }

        public Rect GetGlobalBoundingbox()
        {
            var worldMatrix = GetWorldMatrix();
            var corners = new[] { new Vector2(0, 0), new Vector2(Size.X, 0), new Vector2(0, Size.Y), new Vector2(Size.X, Size.Y) }.Select(p => p * worldMatrix);
            var minX = corners.Min(p => p.X);
            var minY = corners.Min(p => p.Y);
            var maxX = corners.Max(p => p.X);
            var maxY = corners.Max(p => p.Y);
            var rect = new Rect();
            rect.Left = minX;
            rect.Top = minY;
            rect.Right = maxX;
            rect.Bottom = maxY;
            return rect;
        }

        public static bool Intersects(Rect bbox, Rect pageBounds)
        {
            return !(bbox.Right  < pageBounds.Left    ||
                     bbox.Left   > pageBounds.Right   ||
                     bbox.Bottom < pageBounds.Top     ||
                     bbox.Top    > pageBounds.Bottom  );
        }

        public static bool IntersectsFully(Rect contentBounds, Rect cellBounds)
        {
            var l1 = System.Math.Round(contentBounds.Left, 4);
            var l2 = System.Math.Round(cellBounds.Left, 4);
            var t1 = System.Math.Round(contentBounds.Top, 4);
            var t2 = System.Math.Round(cellBounds.Top, 4);
            var r1 = System.Math.Round(contentBounds.Right, 4);
            var r2 = System.Math.Round(cellBounds.Right, 4);
            var b1 = System.Math.Round(contentBounds.Bottom, 4);
            var b2 = System.Math.Round(cellBounds.Bottom, 4);

            return l2 >= l1 &&
                   t2 >= t1 &&
                   r2 <= r1 &&
                   b2 <= b1;
        }

        public static Vector2 GetIntersectAdjustVector(Rect bbox, Rect bbCompare)
        {
            // When positive this bb intersects with bbCompare
            var distRight = bbox.Right - bbCompare.Left;
            var distLeft = bbCompare.Right - bbox.Left;
            var distTop = bbox.Bottom - bbCompare.Top;
            var distBottom = bbCompare.Bottom - bbox.Top;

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

        public string ToHierarchyStringGlobal(int indentLevel = 0)
        {
            var globalX = Position.X.ToString(CultureInfo.InvariantCulture);
            var globalY = Position.Y.ToString(CultureInfo.InvariantCulture);
            var globalRight = (Position.X + Size.X).ToString();
            var globalBottom = (Position.Y + Size.Y).ToString();

            var indent = new string(' ', indentLevel * 4);
            var result = $"{indent}{Name ?? GetType().Name}|" +
                         $"GlobalPos:({Position.X.ToString(CultureInfo.InvariantCulture)},{Position.Y.ToString(CultureInfo.InvariantCulture)}):" +
                         $"GlobalMax:({globalRight},{globalBottom})";
            foreach (var child in ChildObjects)
            {
                result += Environment.NewLine + child.ToHierarchyStringGlobal(indentLevel + 1);
            }
            return result;
        }

        public string ToHierarchyString(int indentLevel = 0)
        {
            var indent = new string(' ', indentLevel * 4);
            var result = $"{indent}{Name ?? GetType().Name}|" +
                         $"Local:({LocalPosition.X.ToString(CultureInfo.InvariantCulture)},{LocalPosition.Y.ToString(CultureInfo.InvariantCulture)}):" +
                         $"Size:({Size.X.ToString(CultureInfo.InvariantCulture)},{Size.Y.ToString(CultureInfo.InvariantCulture)})";
            foreach (var child in ChildObjects)
            {
                result += Environment.NewLine + child.ToHierarchyString(indentLevel + 1);
            }
            return result;
        }
    }
}
