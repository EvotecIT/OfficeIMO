using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private const int MaxPartCloneDepth = 128;

        /// <summary>
        ///     Creates a duplicate of the provided shape and optionally offsets its position using exact document lengths.
        /// </summary>
        internal PowerPointShape DuplicateShape(PowerPointShape shape, OfficeLength offsetX = default, OfficeLength offsetY = default) {
            ArgumentNullException.ThrowIfNull(shape);

            int index = EnsureShapeOnSlide(shape);
            return DuplicatePackageShape(shape, index, offsetX, offsetY);
        }

        /// <summary>
        ///     Moves the shape one step forward in z-order.
        /// </summary>
        internal void BringForward(PowerPointShape shape) {
            ArgumentNullException.ThrowIfNull(shape);

            int index = EnsureShapeOnSlide(shape);
            if (index >= ShapeList.Count - 1) {
                return;
            }

            PowerPointShape next = ShapeList[index + 1];
            PowerPointPartRef part = PartRef;
            OfficeXmlNode element = shape.XmlElement;
            OfficeXmlNode parent = RequireShapeParent(element);

            MoveDrawingNode(parent, element, next.XmlElement.NextNode(), afterAdjacentMarkup: false);
            part.MarkEdited();

            ShapeList[index] = next;
            ShapeList[index + 1] = shape;
        }

        /// <summary>
        ///     Moves the shape one step backward in z-order.
        /// </summary>
        internal void SendBackward(PowerPointShape shape) {
            ArgumentNullException.ThrowIfNull(shape);

            int index = EnsureShapeOnSlide(shape);
            if (index <= 0) {
                return;
            }

            PowerPointShape previous = ShapeList[index - 1];
            PowerPointPartRef part = PartRef;
            OfficeXmlNode element = shape.XmlElement;
            OfficeXmlNode parent = RequireShapeParent(element);

            MoveDrawingNode(parent, element, previous.XmlElement, afterAdjacentMarkup: true);
            part.MarkEdited();

            ShapeList[index] = previous;
            ShapeList[index - 1] = shape;
        }

        /// <summary>
        ///     Moves the shape to the front (top) of the z-order.
        /// </summary>
        internal void BringToFront(PowerPointShape shape) {
            ArgumentNullException.ThrowIfNull(shape);

            int index = EnsureShapeOnSlide(shape);
            if (index >= ShapeList.Count - 1) {
                return;
            }

            PowerPointPartRef part = PartRef;
            OfficeXmlNode element = shape.XmlElement;
            OfficeXmlNode parent = RequireShapeParent(element);

            OfficeXmlNode extension = FindTerminalPresentationExtension(parent);
            MoveDrawingNode(parent, element, extension, afterAdjacentMarkup: true);
            part.MarkEdited();

            ShapeList.RemoveAt(index);
            ShapeList.Add(shape);
        }

        private static OfficeXmlNode FindTerminalPresentationExtension(OfficeXmlNode tree) =>
            FindTerminalExtension(tree, OfficeXmlNamespaces.PresentationML);

        internal static OfficeXmlNode FindTerminalExtension(OfficeXmlNode tree, int extensionNamespace) {
            OfficeXmlNode last = tree.LastChild;
            if (last.Is(extensionNamespace, "extLst")) return last;
            if (!last.Is(MarkupCompatibilityNamespace, "AlternateContent")) return OfficeXmlNode.None;

            // Keep a terminal wrapper in place if any compatibility view supplies the extension list.
            var pending = new Stack<OfficeXmlNode>();
            pending.Push(last);
            while (pending.Count > 0) {
                foreach (OfficeXmlNode branch in pending.Pop().Children()) {
                    if (!branch.Is(MarkupCompatibilityNamespace, "Choice") &&
                        !branch.Is(MarkupCompatibilityNamespace, "Fallback")) continue;
                    if (branch.Child(extensionNamespace, "extLst").Exists) return last;
                    foreach (OfficeXmlNode nested in branch.Children(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                        pending.Push(nested);
                    }
                }
            }
            return OfficeXmlNode.None;
        }

        /// <summary>
        ///     Moves the shape to the back (bottom) of the z-order.
        /// </summary>
        internal void SendToBack(PowerPointShape shape) {
            ArgumentNullException.ThrowIfNull(shape);

            int index = EnsureShapeOnSlide(shape);
            if (index <= 0) {
                return;
            }

            PowerPointPartRef part = PartRef;
            OfficeXmlNode element = shape.XmlElement;
            OfficeXmlNode parent = RequireShapeParent(element);
            OfficeXmlNode insertBefore = ShapeList[0].XmlElement;

            MoveDrawingNode(parent, element, insertBefore, afterAdjacentMarkup: true);
            part.MarkEdited();

            ShapeList.RemoveAt(index);
            ShapeList.Insert(0, shape);
        }

        private static void MoveDrawingNode(OfficeXmlNode parent, OfficeXmlNode element, OfficeXmlNode reference, bool afterAdjacentMarkup) {
            if (element.Tree is { } tree) {
                tree.RemoveKeepingAdjacentMarkup(element.Node);
                int before = reference.IsNone ? OfficeXmlTree.NoNode : reference.Node;
                if (afterAdjacentMarkup) tree.InsertAfterAdjacentMarkup(parent.Node, element.Node, before);
                else tree.InsertBefore(parent.Node, element.Node, before);
            } else {
                element.Remove();
                parent.InsertBefore(element, reference);
            }
        }

        private static OfficeXmlNode RequireShapeParent(OfficeXmlNode element) {
            OfficeXmlNode parent = element.Parent;
            return parent.Exists ? parent : throw new InvalidOperationException("Shape is not attached to a slide.");
        }

        private int EnsureShapeOnSlide(PowerPointShape shape) {
            int index = ShapeList.IndexOf(shape);
            if (index < 0) {
                throw new ArgumentException("Shape does not belong to this slide.", nameof(shape));
            }

            return index;
        }

        private string GetDuplicateBaseName(PowerPointShape shape) {
            switch (shape) {
                case PowerPointAutoShape auto when auto.ShapeType != null:
                    return auto.ShapeType.Value.ToString();
                case PowerPointTextBox textBox when textBox.PlaceholderType == PowerPointPlaceholderType.Title:
                    return "Title";
                case PowerPointTextBox:
                    return "TextBox";
                case PowerPointImage:
                    return "Picture";
                case PowerPointTable:
                    return "Table";
                case PowerPointChart:
                    return "Chart";
                default:
                    return shape.Name ?? "Shape";
            }
        }

        internal static PowerPointShape? WrapPartShape(OfficeXmlNode element, PowerPointPartRef owner) {
            const int presentation = OfficeXmlNamespaces.PresentationML;
            const int drawing = OfficeXmlNamespaces.DrawingML;
            if (element.NamespaceId != presentation) return null;
            bool slide = owner.Kind == PowerPointPartKind.Slide;
            switch (element.LocalName) {
                case "sp":
                    return element.Child(presentation, "txBody").Exists
                        ? new PowerPointTextBox(owner, element)
                        : new PowerPointAutoShape(owner, element);
                case "cxnSp":
                    return new PowerPointConnector(owner, element);
                case "pic":
                    return slide && PowerPointMedia.ReadKind(element) is { } kind
                        ? new PowerPointMedia(owner, element, kind)
                        : new PowerPointImage(owner, element);
                case "grpSp":
                    return new PowerPointGroupShape(owner, element);
                case "graphicFrame":
                    OfficeXmlNode data = element.Child(drawing, "graphic").Child(drawing, "graphicData");
                    if (data.Child(drawing, "tbl").Exists) return new PowerPointTable(owner, element);
                    if (data.Child(OfficeXmlNamespaces.Chart, "chart").Exists || data.Child(PowerPointChart.Cx, "chart").Exists) return new PowerPointChart(owner, element);
                    if (slide && data.Child(OfficeXmlNamespaces.Diagram, "relIds").Exists) return new PowerPointSmartArt(owner, element);
                    return slide && data.Child(presentation, "oleObj").Exists ? new PowerPointEmbeddedObject(owner, element) : null;
                default:
                    return null;
            }
        }
    }
}
