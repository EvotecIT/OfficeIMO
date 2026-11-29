using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private bool TryAdoptPackageLayoutShape(PowerPointShape box) {
            PowerPointPartRef destination = PartRef;
            PowerPointPartRef source = box.OwnerPartRef;
            if (destination.IsSdk || source.IsSdk || !ReferenceEquals(source.Document, destination.Document) ||
                !box.TryGetPackageElement(out OfficeXmlTree nodes, out int index)) return false;
            var shape = new OfficeXmlNode(nodes, index);
            OfficeXmlNode drawing = PowerPointShape.NonVisualDrawingElement(shape, create: false);
            OfficeXmlNode tree = new PSlideView(destination.Root).GetOrAddCSld().GetOrAddSpTree().Element;
            foreach (OfficeXmlNode child in shape.Children()) {
                if (child.Is(OfficeXmlNamespaces.PresentationML, "txBody") ||
                    box is PowerPointTable && child.Is(OfficeXmlNamespaces.DrawingML, "graphic")) continue;
                RehomeLayoutRelationships(child, source);
            }
            drawing.SetUInt32Attribute("id", AllocateShapeId());
            drawing.SetAttribute("name", GenerateUniqueName(box.Name ?? "Content"));
            box.OwnerSlide?.ShapeList.Remove(box);
            OfficeXmlNode moved = MoveLayoutNode(shape, tree, FindTerminalPresentationExtension(tree));
            box.MovePackageShape(this, moved);
            TrackShape(box);
            source.MarkEdited();
            destination.MarkEdited();
            return true;
        }

        /// <summary>Moves a layout node and records its new address for wrappers the caller already holds.</summary>
        internal OfficeXmlNode MoveLayoutNode(OfficeXmlNode node, OfficeXmlNode parent, OfficeXmlNode before = default) {
            if (node.Tree is not { } source || parent.Tree is not { } target || ReferenceEquals(source, target)) {
                if (node.Parent.Exists) node.Remove();
                return parent.InsertBefore(node, before);
            }
            int copied = target.ImportFragment(source, node.Node);
            target.InsertBefore(parent.Node, copied, before.Node);
            var moved = new OfficeXmlNode(target, copied);
            OwnerDocument?.RecordLayoutNodeMove(node, moved, this);
            if (node.Parent.Exists) node.Remove();
            return moved;
        }

        private static void RehomePackageLayoutRelationships(PowerPointDocument document, OfficeXmlNode element,
            PowerPointPartRef source, PowerPointPartRef target) {
            var ids = new Dictionary<string, string>(StringComparer.Ordinal);
            var pending = new Stack<OfficeXmlNode>();
            pending.Push(element);
            while (pending.Count > 0) {
                OfficeXmlNode node = pending.Pop();
                foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                    if (attribute.NamespaceUri is not (
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships" or
                        "http://purl.oclc.org/ooxml/officeDocument/relationships") || attribute.Value.Length == 0) continue;
                    string previous = attribute.Value;
                    if (!ids.TryGetValue(previous, out string? replacement)) {
                        if (!source.TryGetRelationship(previous, out PowerPointRelationship relationship)) continue;
                        replacement = document.LinkPackageLayoutContent(target, relationship);
                        if (replacement == null) continue;
                        ids.Add(previous, replacement);
                    }
                    node.SetAttribute(OfficeXmlNamespaces.Relationships, attribute.LocalName, replacement);
                }
                for (OfficeXmlNode child = node.LastChild; child.Exists; child = child.PreviousSibling) pending.Push(child);
            }
        }
    }

}
