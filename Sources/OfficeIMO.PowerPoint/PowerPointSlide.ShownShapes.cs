using System.Globalization;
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
        /// <param name="includeHidden">Whether hidden shapes are included.</param>
        /// <param name="drawnCharts">Whether an Office 2016 chart that can be drawn replaces its fallback. Text extraction reads
        /// the fallback, as it does when it streams the slide.</param>
        internal IEnumerable<PowerPointShape> EnumerateShownShapes(bool includeHidden = false, bool drawnCharts = true) =>
            CountAlternateContentShapes().Shapes == 0
                ? EnumerateShapesDeep(Shapes, includeHidden)
                : EnumerateShownShapes(ShapeTreeNode, PartRef, includeHidden, 0, new int[1], drawnCharts);

        /// <summary>The visible shapes of the layout and master the slide shows, with the shapes of their groups.</summary>
        internal IEnumerable<PowerPointShape> EnumerateShownInheritedShapes() {
            var count = new int[1];
            return InheritedShapeParts().SelectMany(part => EnumerateShownShapes(ShapeTree(part), part, includeHidden: false, 0, count))
                .Where(shape => !shape.HasPlaceholderShape);
        }

        /// <summary>The top-level shapes among <see cref="EnumerateShownShapes(bool, bool)"/>, hidden ones included.</summary>
        internal IReadOnlyList<PowerPointShape> ShownTopLevelShapes =>
            CountAlternateContentShapes().Shapes == 0
                ? Shapes.OrderBy(shape => shape.DrawingOrder).ToArray()
                : ShownElements(ShapeTreeNode, PartRef).Select(element => WrapSlideShape(element, PartRef)).OfType<PowerPointShape>().ToArray();

        /// <summary>The top-level shapes a PDF or image draws; group members come from <c>GetGroupChildren</c> with <c>shown</c>.</summary>
        internal IReadOnlyList<PowerPointShape> ShapesForExport =>
            CountAlternateContentShapes().Shapes == 0 ? Shapes : ShownTopLevelShapes;

        /// <summary>
        /// What a PDF or image of the slide leaves out or simplifies among the shapes PowerPoint shows, those of the layout and
        /// master included. <paramref name="isDrawn"/> says which shapes the output draws.
        /// </summary>
        internal IEnumerable<(string Message, OfficeConversionLossKind LossKind)> DescribeExportGaps(Func<PowerPointShape, bool> isDrawn) {
            int omitted = 0, equations = 0;
            CountExportGaps(ShapeTreeNode, PartRef, isDrawn, ref omitted, ref equations);
            foreach (PowerPointPartRef part in InheritedShapeParts()) {
                CountExportGaps(ShapeTree(part), part, shape => !shape.HasPlaceholderShape && isDrawn(shape), ref omitted, ref equations);
            }
            if (omitted > 0) {
                yield return (omitted.ToString(CultureInfo.InvariantCulture)
                    + " shape(s) of a kind such as ink are not drawn.", OfficeConversionLossKind.Omission);
            }
            if (equations > 0) {
                yield return (equations.ToString(CultureInfo.InvariantCulture)
                    + " equation(s) are drawn as text on one line.", OfficeConversionLossKind.Approximation);
            }
        }

        private void CountExportGaps(OfficeXmlNode container, PowerPointPartRef owner, Func<PowerPointShape, bool> isDrawn, ref int omitted, ref int equations) {
            foreach (OfficeXmlNode child in container.Children()) {
                bool alternate = child.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent");
                OfficeXmlNode[] shown = alternate
                    ? ShownElements(ShownBranch(child, owner), owner).ToArray()
                    : new[] { child };
                if (shown.Length == 0) omitted++;
                foreach (OfficeXmlNode element in shown) {
                    if (WrapSlideShape(element, owner) is { } shape) CountExportGaps(shape, owner, isDrawn, ref omitted, ref equations);
                    else if (alternate || element.LocalName == "contentPart") omitted++;
                }
            }
        }

        private void CountExportGaps(PowerPointShape shape, PowerPointPartRef owner, Func<PowerPointShape, bool> isDrawn, ref int omitted, ref int equations) {
            if (!isDrawn(shape)) return;
            if (shape is PowerPointGroupShape) CountExportGaps(shape.XmlElement, owner, isDrawn, ref omitted, ref equations);
            else equations += shape.XmlElement.Descendants(OfficeXmlNamespaces.Math, "oMath").Count;
        }

        /// <summary>How many modern and classic comments the slide has, for exports that leave them out.</summary>
        internal int CommentCount => Comments.Count + ClassicComments.Count;

        private OfficeXmlNode ShapeTreeNode => ShapeTree(PartRef);

        private IEnumerable<PowerPointShape> EnumerateShownShapes(OfficeXmlNode container, PowerPointPartRef owner, bool includeHidden, int depth, int[] count, bool drawnCharts = true) {
            if (depth > PowerPointSlideReader.MaxGroupDepth) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxGroupDepth", PowerPointSlideReader.MaxGroupDepth, message: "The grouped-shape nesting depth exceeds the configured limit.");
            }
            foreach (OfficeXmlNode element in ShownElements(container, drawnCharts ? owner : default)) {
                if (WrapSlideShape(element, owner) is not { } shape || (!includeHidden && shape.Hidden)) continue;
                if (++count[0] > PowerPointSlideReader.MaxShapeCount) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxShapeCount", PowerPointSlideReader.MaxShapeCount, message: "The shape count exceeds the configured inspection limit.");
                }
                yield return shape;
                if (shape is not PowerPointGroupShape) continue;
                foreach (PowerPointShape child in EnumerateShownShapes(element, owner, includeHidden, depth + 1, count, drawnCharts)) yield return child;
            }
        }

        /// <summary>The children of a shape tree or group, with the branch PowerPoint picks in place of alternate content.</summary>
        internal static IEnumerable<OfficeXmlNode> ShownElements(OfficeXmlNode container, PowerPointPartRef owner = default) {
            foreach (OfficeXmlNode child in container.Children()) {
                if (!child.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                    yield return child;
                    continue;
                }
                foreach (OfficeXmlNode selected in ShownElements(ShownBranch(child, owner), owner)) yield return selected;
            }
        }

        // An Office 2016 chart keeps the picture of its fallback unless the chart itself can be drawn.
        private static OfficeXmlNode ShownBranch(OfficeXmlNode alternate, PowerPointPartRef owner) {
            OfficeXmlNode chart = OfficeOpenXmlChartExReader.FindDrawnChoice(alternate,
                data => data.Child(PowerPointChart.Cx, "chart").Attribute(OfficeXmlNamespaces.Relationships, "id") is { } id &&
                    owner.TryGetRelationship(id, out PowerPointRelationship relationship) && !relationship.TargetPart.IsNone ? relationship.TargetPart.Root : default,
                data => data.Ancestor(OfficeXmlNamespaces.PresentationML, "graphicFrame") is { Exists: true } frame &&
                    new PowerPointChart(owner, frame).TryGetOfficeSnapshot(null, null, out _, out _, out _));
            return chart.Exists ? chart : PowerPointMarkupCompatibility.SelectBranch(alternate, OfficeOpenXmlFileFormatVersion.Microsoft365);
        }
    }

    public partial class PowerPointShape {
        /// <summary>Whether the shape sits in a group or in alternate content instead of directly on the slide.</summary>
        internal bool IsNestedOnSlide => IsNesting(XmlElement.Parent);

        /// <summary>Whether the shape or a group around it is hidden.</summary>
        internal bool IsHiddenOnSlide {
            get {
                if (Hidden) return true;
                for (OfficeXmlNode element = XmlElement.Parent; IsNesting(element); element = element.Parent) {
                    if (element.Child(OfficeXmlNamespaces.PresentationML, "nvGrpSpPr").Child(OfficeXmlNamespaces.PresentationML, "cNvPr")
                            .BooleanAttribute("hidden") == true) return true;
                }
                return false;
            }
        }

        /// <summary>The place of the shape in the drawing order of the slide, with every shape of a group counted on its own.</summary>
        internal int SlideLayerIndex {
            get {
                int order = 0;
                for (OfficeXmlNode element = XmlElement; ; element = element.Parent) {
                    foreach (OfficeXmlNode sibling in element.Parent.Children()) {
                        if (sibling.Equals(element)) break;
                        order += CountLayers(sibling);
                    }
                    if (!IsNesting(element.Parent)) return order;
                }
            }
        }

        private static int CountLayers(OfficeXmlNode element) {
            if (!IsNesting(element)) return IsDrawingElement(element) ? 1 : 0;
            int count = 0;
            foreach (OfficeXmlNode child in element.Children()) count += CountLayers(child);
            return count;
        }

        private static bool IsNesting(OfficeXmlNode parent) =>
            parent.Is(OfficeXmlNamespaces.PresentationML, "grpSp") || parent.NamespaceId == OfficeXmlNamespaces.MarkupCompatibility;
    }
}
