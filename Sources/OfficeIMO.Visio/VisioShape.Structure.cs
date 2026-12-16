namespace OfficeIMO.Visio {
    public sealed partial class VisioShape {
        /// <summary>
        /// Moves a shape into this group. A shape already on the page keeps its owner page and leaves its current parent;
        /// its position is kept as is, so give it coordinates in this group's local frame.
        /// </summary>
        /// <param name="child">Shape to add.</param>
        /// <param name="index">Insertion index among the children, or -1 to append.</param>
        /// <returns>The added child.</returns>
        public VisioShape AddChild(VisioShape child, int index = -1) {
            ArgumentNullException.ThrowIfNull(child);
            if (index < -1 || index > _children.Count) throw new ArgumentOutOfRangeException(nameof(index), "Child index must be -1 or within the current children.");
            if (child.OwnerPage != null && OwnerPage == child.OwnerPage) {
                OwnerPage.ReparentShape(child, this, index);
            } else if (index < 0) {
                ChildList.Add(child);
            } else {
                ChildList.Insert(index, child);
            }

            return child;
        }

        /// <summary>Removes this shape, with its children, from its group or page.</summary>
        /// <returns><see langword="true"/> when the shape was attached to a group or page.</returns>
        public bool Remove() {
            if (Parent != null) return Parent.ChildList.Remove(this);
            return OwnerPage != null && OwnerPage.ShapeList.Remove(this);
        }

        /// <summary>Removes this group and puts its children where the group was.</summary>
        /// <returns>The children that were promoted.</returns>
        public IReadOnlyList<VisioShape> Ungroup() {
            if (OwnerPage == null) throw new InvalidOperationException("The group is not part of a page.");
            return OwnerPage.UngroupShape(this);
        }
    }
}
