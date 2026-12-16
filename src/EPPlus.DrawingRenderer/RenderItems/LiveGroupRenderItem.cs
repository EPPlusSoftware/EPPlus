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
    public sealed class LiveGroupRenderItem : GroupRenderItem
    {
        readonly Func<Vector2> _positionOffset;

        /// <summary>
        /// Creates a live group.
        /// </summary>
        /// <param name="parent">The parent</param>
        /// <param name="positionOffset">Computes the offset added to the stored position each time the position is read</param>
        public LiveGroupRenderItem(BoundingBox parent, Func<Vector2> positionOffset) : base(parent)
        {
            _positionOffset = positionOffset;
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
