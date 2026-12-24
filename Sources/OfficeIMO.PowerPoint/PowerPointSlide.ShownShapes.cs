using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>
        /// The shapes the slide shows, for outputs that only read them: those of <see cref="EnumerateShapesDeep(IEnumerable{PowerPointShape}, bool)"/>
        /// and, at their place in the drawing order, the shapes of the markup-compatibility branch PowerPoint picks, which
        /// <see cref="Shapes"/> leaves out. PowerPoint stores text boxes with equations and newer charts that way.
        /// </summary>
        internal IEnumerable<PowerPointShape> EnumerateShownShapes(bool includeHidden = false) =>
            CountAlternateContentShapes().Shapes == 0
                ? EnumerateShapesDeep(Shapes, includeHidden)
                : EnumerateShownShapes(ShapeTreeNode, includeHidden, 0, new int[1]);

        /// <summary>The top-level shapes among <see cref="EnumerateShownShapes(bool)"/>, hidden ones included.</summary>
        internal IReadOnlyList<PowerPointShape> ShownTopLevelShapes =>
            CountAlternateContentShapes().Shapes == 0
                ? Shapes.OrderBy(shape => shape.DrawingOrder).ToArray()
                : ShownElements(ShapeTreeNode).Select(element => WrapSlideShape(element, PartRef)).OfType<PowerPointShape>().ToArray();

        /// <summary>How many modern and classic comments the slide has, for exports that leave them out.</summary>
        internal int CommentCount => Comments.Count + ClassicComments.Count;

        private OfficeXmlNode ShapeTreeNode =>
            PartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "cSld").Child(OfficeXmlNamespaces.PresentationML, "spTree");

        private IEnumerable<PowerPointShape> EnumerateShownShapes(OfficeXmlNode container, bool includeHidden, int depth, int[] count) {
            if (depth > PowerPointSlideReader.MaxGroupDepth) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxGroupDepth", PowerPointSlideReader.MaxGroupDepth, message: "The grouped-shape nesting depth exceeds the configured limit.");
            }
            foreach (OfficeXmlNode element in ShownElements(container)) {
                if (WrapSlideShape(element, PartRef) is not { } shape || (!includeHidden && shape.Hidden)) continue;
                if (++count[0] > PowerPointSlideReader.MaxShapeCount) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxShapeCount", PowerPointSlideReader.MaxShapeCount, message: "The shape count exceeds the configured inspection limit.");
                }
                yield return shape;
                if (shape is not PowerPointGroupShape) continue;
                foreach (PowerPointShape child in EnumerateShownShapes(element, includeHidden, depth + 1, count)) yield return child;
            }
        }

        /// <summary>The children of a shape tree or group, with the branch PowerPoint picks in place of alternate content.</summary>
        internal static IEnumerable<OfficeXmlNode> ShownElements(OfficeXmlNode container) {
            foreach (OfficeXmlNode child in container.Children()) {
                if (!child.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                    yield return child;
                    continue;
                }
                OfficeXmlNode branch = PowerPointMarkupCompatibility.SelectBranch(child, OfficeOpenXmlFileFormatVersion.Microsoft365);
                foreach (OfficeXmlNode selected in ShownElements(branch)) yield return selected;
            }
        }
    }

    public partial class PowerPointShape {
        /// <summary>Whether the shape sits in a group or in alternate content instead of directly on the slide.</summary>
        internal bool IsNestedOnSlide => IsNesting(XmlElement.Parent);

        /// <summary>The drawing order, on the slide, of the shape or of the outermost group or alternate content around it.</summary>
        internal int SlideLayerIndex {
            get {
                if (!IsNestedOnSlide) return DrawingOrder;
                OfficeXmlNode element = XmlElement;
                while (IsNesting(element.Parent)) element = element.Parent;
                int order = 0;
                foreach (OfficeXmlNode sibling in element.Parent.Children()) {
                    if (sibling.Equals(element)) break;
                    if (IsDrawingElement(sibling)) order++;
                }
                return order;
            }
        }

        private static bool IsNesting(OfficeXmlNode parent) =>
            parent.Is(OfficeXmlNamespaces.PresentationML, "grpSp") || parent.NamespaceId == OfficeXmlNamespaces.MarkupCompatibility;
    }
}
