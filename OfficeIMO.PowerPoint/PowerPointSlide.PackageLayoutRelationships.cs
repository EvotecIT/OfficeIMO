using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>Moves a materialized shape together with its interaction relationships.</summary>
        internal void AdoptLayoutShape(PowerPointShape box) {
            if (ReferenceEquals(box.OwnerSlide, this)) return;
            PowerPointPartRef destination = PartRef;
            PowerPointPartRef source = box.OwnerPartRef;
            if (destination.IsSdk || source.IsSdk || !ReferenceEquals(source.Document, destination.Document) ||
                !box.TryGetPackageElement(out OfficeXmlTree nodes, out int index)) {
                throw new InvalidOperationException("A materialized shape must belong to this presentation's package.");
            }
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
        }

        /// <summary>Gives content moving to this slide relationships to the same targets.</summary>
        internal void RehomeLayoutRelationships(OfficeXmlNode element, PowerPointPartRef source) {
            if (element.IsNone || source.IsNone || source.Equals(PartRef)) return;
            PowerPointPartRef target = PartRef;
            if (element.Tree == null || source.IsSdk || target.IsSdk || OwnerDocument is not { } document ||
                !ReferenceEquals(source.Document, document)) {
                throw new InvalidOperationException("A materialized relationship must belong to this presentation's package.");
            }
            RehomePackageLayoutRelationships(document, element, source, target);
        }

        /// <summary>Releases unused source relationships once every continuation slice has bound.</summary>
        internal void RemoveUnusedMaterializationRelationships() =>
            (OwnerDocument ?? throw new InvalidOperationException("The slide is not part of a presentation."))
                .CollectUnusedPackageLayoutContent(PartRef);

        /// <summary>Captures notes so rejected content can restore its original text and relationships.</summary>
        internal Action CaptureLayoutNotesRollback() =>
            (OwnerDocument ?? throw new InvalidOperationException("The slide is not part of a presentation."))
                .CapturePackageLayoutNotesRollback(this);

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
