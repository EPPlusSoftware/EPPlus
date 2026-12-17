using EPPlus.Graphics;
using System;
using Vector2 = EPPlus.Graphics.Geometry.Vector2;

namespace EPPlus.DrawingRenderer.RenderItems
{
    /// <summary>
    /// A group whose position is computed when read: the function is added to the stored position.
    /// Use it for a position that depends on other items, so it can never be stale.
    /// A typical use is the parent-pivot pattern: a group at the rotation point holds the rotation,
    /// and a group under it moves the content back by the same amount.
    /// </summary>
    public sealed class GroupRenderItemRotOffset : GroupRenderItem
    {
        readonly Func<Vector2> _positionOffset;

        /// <summary>
        /// Creates a live group.
        /// </summary>
        /// <param name="parent">The parent</param>
        /// <param name="positionOffset">Computes the offset added to the stored position each time the position is read</param>
        public GroupRenderItemRotOffset(BoundingBox parent, Func<Vector2> positionOffset) : base(parent)
        {
            _positionOffset = positionOffset;
        }

        /// <summary>
        /// Creates the parent-pivot pattern: a group at the pivot that holds the rotation, and a group under it that moves back by the pivot.
        /// Content added to the returned group turns around the pivot, in the model and in the SVG alike.
        /// Both groups read the pivot when their position is read, so it is never stale.
        /// </summary>
        /// <param name="parent">The parent. The pivot is in its coordinates.</param>
        /// <param name="pivot">Computes the point to turn around</param>
        /// <param name="rotationGroup">The group at the pivot: set its rotation</param>
        /// <param name="name">The name prefix of the two groups</param>
        /// <returns>The group to add the content to</returns>
        public static GroupRenderItemRotOffset CreatePivot(BoundingBox parent, Func<Vector2> pivot, out GroupRenderItemRotOffset rotationGroup, string name = "Pivot")
        {
            rotationGroup = new GroupRenderItemRotOffset(parent, pivot);
            rotationGroup.Name = name;
            var content = new GroupRenderItemRotOffset(rotationGroup, () => -pivot());
            content.Name = name + "Offset";
            return content;
        }

        /// <summary>
        /// The stored position plus the computed offset. Setting it stores the value minus the current offset.
        /// </summary>
        public override Vector2 LocalPosition
        {
            //The function is null while the base constructor runs.
            get { return _positionOffset == null ? base.LocalPosition : base.LocalPosition + _positionOffset(); }
            set { base.LocalPosition = _positionOffset == null ? value : value - _positionOffset(); }
        }
    }
}
