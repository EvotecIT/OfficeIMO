using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        internal IReadOnlyList<PowerPointShape> GetGroupChildren(PowerPointGroupShape groupShape,
            int maximumChildren = int.MaxValue, bool shown = false) {
            ArgumentNullException.ThrowIfNull(groupShape);
            ArgumentOutOfRangeException.ThrowIfNegative(maximumChildren);

            PowerPointPartRef owner = groupShape.OwnerPartRef;
            if (owner.IsNone) owner = PartRef;
            var children = new List<PowerPointShape>();
            foreach (OfficeXmlNode element in shown ? ShownElements(groupShape.XmlElement, owner) : groupShape.XmlElement.Children().ToList()) {
                if (WrapSlideShape(element, owner) is not { } shape) continue;
                if (children.Count >= maximumChildren) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxShapeCount", maximumChildren, message: "The shape count exceeds the configured inspection limit.");
                }
                children.Add(shape);
            }

            return children;
        }

        /// <summary>
        ///     Enumerates a shape tree in drawing order, including nested group children while preserving
        ///     inherited hidden state.
        /// </summary>
        public IEnumerable<PowerPointShape> EnumerateShapesDeep(IEnumerable<PowerPointShape> shapes,
            bool includeHidden = false) {
            return EnumerateShapesDeep(shapes, includeHidden, int.MaxValue, 128);
        }

        internal IEnumerable<PowerPointShape> EnumerateShapesDeep(IEnumerable<PowerPointShape> shapes,
            bool includeHidden, int maximumShapeCount, int maximumGroupDepth) {
            ArgumentNullException.ThrowIfNull(shapes);

            var stack = new Stack<(IEnumerator<PowerPointShape> Enumerator, int Depth, bool CountOnMove)>();
            stack.Push((shapes.GetEnumerator(), 0, true));
            int scheduledShapeCount = 0;
            int shapeCount = 0;
            try {
                while (stack.Count > 0) {
                    (IEnumerator<PowerPointShape> enumerator, int depth, bool countOnMove) = stack.Peek();
                    if (!enumerator.MoveNext()) {
                        stack.Pop().Enumerator.Dispose();
                        continue;
                    }
                    if (countOnMove && ++scheduledShapeCount > maximumShapeCount) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxShapeCount", maximumShapeCount, message: "The shape count exceeds the configured inspection limit.");
                    }
                    PowerPointShape shape = enumerator.Current;
                    if (!includeHidden && shape.Hidden) continue;
                    if (depth > maximumGroupDepth) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxGroupDepth", maximumGroupDepth, message: "The grouped-shape nesting depth exceeds the configured limit.");
                    }
                    if (++shapeCount > maximumShapeCount) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxShapeCount", maximumShapeCount, message: "The shape count exceeds the configured inspection limit.");
                    }
                    yield return shape;
                    if (shape is not PowerPointGroupShape groupShape) continue;
                    int remainingShapeCount = maximumShapeCount - scheduledShapeCount;
                    IReadOnlyList<PowerPointShape> children = GetGroupChildren(groupShape, remainingShapeCount);
                    scheduledShapeCount += children.Count;
                    stack.Push((children.GetEnumerator(), depth + 1, false));
                }
            } finally {
                while (stack.Count > 0) stack.Pop().Enumerator.Dispose();
            }
        }

        private List<PowerPointShape> GroupLayoutChildren(PowerPointGroupShape groupShape, out OfficeRect bounds) {
            ArgumentNullException.ThrowIfNull(groupShape);
            List<PowerPointShape> children = GetGroupChildren(groupShape, int.MaxValue).ToList();
            bounds = GetGroupChildBounds(groupShape, children);
            return children;
        }

        /// <summary>Aligns the shapes of a group within the group's child bounds.</summary>
        public void AlignGroupChildren(PowerPointGroupShape groupShape, PowerPointShapeAlignment alignment) {
            List<PowerPointShape> children = GroupLayoutChildren(groupShape, out OfficeRect bounds);
            if (children.Count == 0) return;
            AlignShapes(children, alignment, bounds);
        }

        /// <summary>Distributes the shapes of a group evenly within the group's child bounds.</summary>
        /// <param name="groupShape">Group whose shapes are arranged.</param>
        /// <param name="distribution">Axis along which shapes are distributed.</param>
        /// <param name="crossAxisAlignment">Optional alignment on the axis perpendicular to the distribution.</param>
        public void DistributeGroupChildren(PowerPointGroupShape groupShape, PowerPointShapeDistribution distribution,
            PowerPointShapeAlignment? crossAxisAlignment = null) {
            List<PowerPointShape> children = GroupLayoutChildren(groupShape, out OfficeRect bounds);
            if (children.Count < 2) return;
            DistributeShapes(children, distribution, bounds, crossAxisAlignment);
        }

        /// <summary>Distributes the shapes of a group with a fixed spacing within the group's child bounds.</summary>
        public void DistributeGroupChildrenWithSpacing(PowerPointGroupShape groupShape, PowerPointShapeDistribution distribution,
            PowerPointShapeSpacingOptions? options = null) {
            List<PowerPointShape> children = GroupLayoutChildren(groupShape, out OfficeRect bounds);
            if (children.Count < 2) return;
            DistributeShapesWithSpacing(children, distribution, bounds, options);
        }

        /// <summary>Stacks the shapes of a group within the group's child bounds.</summary>
        public void StackGroupChildren(PowerPointGroupShape groupShape, PowerPointShapeStackDirection direction,
            PowerPointShapeStackOptions? options = null) {
            List<PowerPointShape> children = GroupLayoutChildren(groupShape, out OfficeRect bounds);
            if (children.Count == 0) return;
            StackShapes(children, direction, bounds, options);
        }

        /// <summary>Arranges the shapes of a group into a fixed grid within the group's child bounds.</summary>
        public void ArrangeGroupChildrenInGrid(PowerPointGroupShape groupShape, int columns, int rows,
            PowerPointShapeGridOptions? options = null) {
            List<PowerPointShape> children = GroupLayoutChildren(groupShape, out OfficeRect bounds);
            if (children.Count == 0) return;
            ArrangeShapesInGrid(children, columns, rows, bounds, options);
        }

        /// <summary>Arranges the shapes of a group into an automatically sized grid within the group's child bounds.</summary>
        public void ArrangeGroupChildrenInGridAuto(PowerPointGroupShape groupShape, PowerPointShapeGridOptions? options = null) {
            List<PowerPointShape> children = GroupLayoutChildren(groupShape, out OfficeRect bounds);
            if (children.Count == 0) return;
            ArrangeShapesInGridAuto(children, bounds, options);
        }

        internal static OfficeRect GetGroupChildBounds(PowerPointGroupShape groupShape,
            IReadOnlyList<PowerPointShape> children) {
            const int drawing = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode transform = groupShape.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "grpSpPr").Child(drawing, "xfrm");
            OfficeXmlNode offset = transform.Child(drawing, "chOff");
            OfficeXmlNode extents = transform.Child(drawing, "chExt");
            long? x = offset.Int64Attribute("x");
            long? y = offset.Int64Attribute("y");
            long? cx = extents.Int64Attribute("cx");
            long? cy = extents.Int64Attribute("cy");

            if (x.HasValue && y.HasValue && cx.HasValue && cy.HasValue) {
                return new OfficeRect(OfficeIMO.OfficeLength.Emus(x.Value),OfficeIMO.OfficeLength.Emus(y.Value),OfficeIMO.OfficeLength.Emus(cx.Value),OfficeIMO.OfficeLength.Emus(cy.Value));
            }

            if (children.Count == 0) {
                return new OfficeRect(OfficeIMO.OfficeLength.Emus(0),OfficeIMO.OfficeLength.Emus(0),OfficeIMO.OfficeLength.Emus(0),OfficeIMO.OfficeLength.Emus(0));
            }

            return GetSelectionBounds(children);
        }
    }
}
