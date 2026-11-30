using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Dgm = DocumentFormat.OpenXml.Drawing.Diagrams;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private const int MaxPartCloneDepth = 128;

        /// <summary>
        ///     Creates a duplicate of the provided shape and optionally offsets its position using exact document lengths.
        /// </summary>
        public PowerPointShape DuplicateShape(PowerPointShape shape, OfficeLength offsetX = default, OfficeLength offsetY = default) {
            ArgumentNullException.ThrowIfNull(shape);

            int index = EnsureShapeOnSlide(shape);
            return DuplicatePackageShape(shape, index, offsetX, offsetY);
        }

        /// <summary>
        ///     Moves the shape one step forward in z-order.
        /// </summary>
        public void BringForward(PowerPointShape shape) {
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
        public void SendBackward(PowerPointShape shape) {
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
        public void BringToFront(PowerPointShape shape) {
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
        public void SendToBack(PowerPointShape shape) {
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

        private PowerPointShape? CreateShapeFromElement(OpenXmlElement element) {
            return CreateShapeFromElement(element, SlidePart);
        }

        private PowerPointShape? WrapSdkSlideShape(OfficeXmlNode element, PowerPointPartRef owner) =>
            WrapPartShape(element, owner)?.AttachTo(this, owner);

        internal static PowerPointShape? WrapPartShape(OfficeXmlNode element, PowerPointPartRef owner) {
            if (element.Tree != null) return PowerPointMasterSurface.CreatePackageShape(owner, element);
            return element.SdkElement is OpenXmlElement sdk && owner.Current.SdkPart is OpenXmlPartContainer part
                ? CreateShapeFromElement(sdk, part)
                : null;
        }

        internal static PowerPointShape? CreateShapeFromElement(OpenXmlElement element, OpenXmlPartContainer ownerPart) {
            PowerPointPartRef part = PowerPointPartRef.FromSdk(ownerPart);
            OfficeXmlNode node = OfficeXmlNode.FromSdk(element);
            switch (element) {
                case Shape s:
                    return s.TextBody != null ? new PowerPointTextBox(part, node) : new PowerPointAutoShape(part, node);
                case ConnectionShape:
                    return new PowerPointConnectionShape(part, node);
                case Picture:
                    return ownerPart is SlidePart && PowerPointMedia.ReadKind(node) is { } kind
                        ? new PowerPointMedia(part, node, kind)
                        : new PowerPointImage(part, node);
                case GroupShape:
                    return new PowerPointGroupShape(part, node);
                case GraphicFrame g when g.Graphic?.GraphicData?.GetFirstChild<A.Table>() != null:
                    return new PowerPointTable(part, node);
                case GraphicFrame g when g.Graphic?.GraphicData?.GetFirstChild<C.ChartReference>() != null:
                    return new PowerPointChart(part, node);
                case GraphicFrame g when g.Graphic?.GraphicData?.GetFirstChild<Dgm.RelationshipIds>() != null && ownerPart is SlidePart:
                    return new PowerPointSmartArt(part, node);
                case GraphicFrame g when g.Graphic?.GraphicData?.GetFirstChild<OleObject>() != null
                                         && ownerPart is SlidePart:
                    return new PowerPointOleObject(part, node);
                default:
                    return null;
            }
        }

    }
}
