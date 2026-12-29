using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private ConditionalWeakTable<OfficeXmlTree, HashSet<int>>? _detachedPackageShapes;

        private void RemoveShapeElement(PowerPointShape shape, int index) {
            PowerPointPartRef part = PartRef;
            OfficeXmlNode element = shape.XmlElement;
            _ = RequireShapeParent(element);
            HashSet<string> relationships = GetRemovedShapeRelationships(element);
            HashSet<string> drawings = DiagramDrawings(part, element);
            IReadOnlyList<PowerPointClassicAnimation> previous = ReadClassicAnimations();
            if (previous.Count > 0) {
                var removedIds = new HashSet<uint>();
                foreach (OfficeXmlNode child in ShapeNodesToRenumber(element)) {
                    OfficeXmlNode drawing = PowerPointShape.NonVisualDrawingElement(child, create: false);
                    if (drawing.UInt32Attribute("id") is uint id) removedIds.Add(id);
                }
                PowerPointClassicAnimation[] remaining = previous.Where(animation => !removedIds.Contains(animation.ShapeId)).ToArray();
                if (remaining.Length != previous.Count) SetClassicAnimations(remaining);
            }

            if (element.Tree is { } tree) RetainDetachedPackageShape(tree, element.Node);
            element.Remove();
            ShapeList.RemoveAt(index);
            // The slide itself does not name the stored drawing of a diagram, so another diagram can still use it.
            if (drawings.Count > 0) {
                drawings.ExceptWith(DiagramDrawings(part, part.Root));
                relationships.UnionWith(drawings);
            }
            foreach (string id in relationships) part.RemoveRelationshipIfUnused(id, part, deleteDetachedGraph: true);
            part.MarkEdited();
        }

        // The relationships to the stored drawings that the data of the diagrams in an element names.
        private static HashSet<string> DiagramDrawings(PowerPointPartRef part, OfficeXmlNode element) {
            var drawings = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode ids in element.ContentDescendants(OfficeXmlNamespaces.Diagram, "relIds")) {
                if (ids.Attribute(OfficeXmlNamespaces.Relationships, "dm") is not { } id || !part.TryGetRelationship(id, out PowerPointRelationship data) || data.IsExternal) continue;
                foreach (OfficeXmlNode list in data.TargetPart.Root.Children()) {
                    if (list.LocalName != "extLst") continue;
                    foreach (OfficeXmlNode item in list.Children()) {
                        foreach (OfficeXmlNode extension in item.Children())
                            if (extension.LocalName == "dataModelExt" && extension.Attribute("relId") is { Length: > 0 } drawing) drawings.Add(drawing);
                    }
                }
            }
            return drawings;
        }

        internal bool RetainsClearedPackageContent { get; private set; }

        internal void RetainClearedPackageContent(OfficeXmlTree tree) {
            RetainsClearedPackageContent = true;
            RetainDetachedPackageShape(tree, tree.Root);
        }

        internal void RetainDetachedPackageShape(OfficeXmlTree tree, int node) {
            HashSet<int> detached = (_detachedPackageShapes ??= new ConditionalWeakTable<OfficeXmlTree, HashSet<int>>())
                .GetValue(tree, static _ => new HashSet<int>());
            if (detached.Count == 0) tree.RetainSourceBytes();
            detached.Add(node);
        }

        /// <summary>Whether the node is in a detached shape whose wrapper still owns its XML.</summary>
        internal bool IsInDetachedPackageShape(OfficeXmlNode node) {
            if (node.Tree is not { } tree || _detachedPackageShapes == null
                || !_detachedPackageShapes.TryGetValue(tree, out HashSet<int>? detachedRoots)) return false;
            int root = node.Node;
            for (int parent = tree.ParentOf(root); parent != OfficeXmlTree.NoNode; parent = tree.ParentOf(root)) root = parent;
            return detachedRoots.Contains(root);
        }

        private static HashSet<string> GetRemovedShapeRelationships(OfficeXmlNode element) {
            string relationshipNamespace = OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.Relationships)!;
            const string strictRelationships = "http://purl.oclc.org/ooxml/officeDocument/relationships";
            var relationships = new HashSet<string>(StringComparer.Ordinal);
            var pending = new Stack<OfficeXmlNode>();
            pending.Push(element);
            while (pending.Count > 0) {
                OfficeXmlNode node = pending.Pop();
                foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                    if ((attribute.NamespaceUri == relationshipNamespace || attribute.NamespaceUri == strictRelationships) &&
                        attribute.Value.Length != 0) relationships.Add(attribute.Value);
                }
                for (OfficeXmlNode child = node.LastChild; child.Exists; child = child.PreviousSibling) pending.Push(child);
            }
            return relationships;
        }
    }
}
