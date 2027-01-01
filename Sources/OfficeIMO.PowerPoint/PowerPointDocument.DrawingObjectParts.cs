using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// Keeps the parts of charts, diagrams, embedded files and ink with one object each. Office refuses files where two
    /// charts or diagrams name the same part, and edits of one object would change the other.
    /// </summary>
    public sealed partial class PowerPointDocument {
        /// <summary>Gives every object in a copied shape its own parts.</summary>
        internal void CopyObjectParts(PowerPointPartRef owner, OfficeXmlNode clone) {
            // A read-only presentation can't be saved, so its copies stay as they are.
            if (EditablePackage is not { } package) return;
            if (SeparateObjectParts(package, owner.Name, clone, used: null).Count > 0) PackageStructureChanged();
        }

        /// <summary>
        /// Gives the second and later objects that name the same part their own copy, in the slides, layouts and masters of the
        /// presentation. Earlier versions wrote such files when a group was duplicated.
        /// </summary>
        private void SeparateSharedObjects(OfficeOpcEditablePackage package) {
            var used = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            bool changed = false;
            foreach (string name in package.PartNames.ToArray()) {
                if (package.GetContentType(name) is not (OfficeOpcContentTypes.Slide or OfficeOpcContentTypes.SlideLayout or OfficeOpcContentTypes.SlideMaster)) continue;
                try {
                    // Most slides have no such object and are not read.
                    if (!RelationshipsOf(package, name).Any(edge => IsObjectPart(package, edge.Target))) continue;
                    OfficeXmlTree tree = package.GetXml(name);
                    var root = new OfficeXmlNode(tree, tree.Root);
                    List<OfficeXmlNode> separated = SeparateObjectParts(package, name, root, used);
                    if (separated.Count == 0) continue;
                    changed = true;
                    uint next = SeparateShapeIds(root, separated);
                    foreach (PowerPointSlide slide in Slides) {
                        if (next > 0U && OfficeAsciiIgnoreCaseComparer.Instance.Equals(slide.PackagePartName, name)) slide.ReserveShapeIdsThrough(next);
                    }
                } catch (Exception exception) when (exception is InvalidDataException or IOException or System.Xml.XmlException) {
                    // A damaged or oversized slide is reported where the slide itself is read.
                }
            }
            if (changed) PackageStructureChanged();
        }

        private static bool IsObjectPart(OfficeOpcEditablePackage package, string target) =>
            package.GetContentType(target) is { } type
            && !type.StartsWith("image/", StringComparison.OrdinalIgnoreCase)
            && !type.StartsWith("audio/", StringComparison.OrdinalIgnoreCase)
            && !type.StartsWith("video/", StringComparison.OrdinalIgnoreCase)
            && type is not (OfficeOpcContentTypes.Slide or OfficeOpcContentTypes.SlideLayout or OfficeOpcContentTypes.SlideMaster
                or OfficeOpcContentTypes.NotesSlide or "application/vnd.openxmlformats-officedocument.theme+xml");

        // Returns the objects that got their own parts. Without a set of used parts, all of them do.
        private List<OfficeXmlNode> SeparateObjectParts(OfficeOpcEditablePackage package, string owner, OfficeXmlNode root, HashSet<string>? used) {
            var separated = new List<OfficeXmlNode>();
            Dictionary<string, OfficeOpcRelationship>? edges = ReadEditablePackageRelationships(package, owner)?.ToDictionary(edge => edge.Id, StringComparer.Ordinal);
            if (edges == null) return separated;
            // The branches of one alternate content show the same object, so they keep the same parts.
            var copies = new Dictionary<(OfficeXmlNode Container, string Id), string>();
            var replaced = new HashSet<string>(StringComparer.Ordinal);
            var seen = new HashSet<(OfficeXmlNode Container, string Id)>();
            foreach (OfficeXmlNode element in SelfAndDescendants(root).ToList()) {
                string relationships = element.Tree!.Namespaces.GetUri(OfficeXmlNamespaces.Relationships);
                List<OfficeXmlAttribute> references = element.Attributes().Where(attribute =>
                    attribute.NamespaceUri == relationships
                    && edges.TryGetValue(attribute.Value, out OfficeOpcRelationship? edge) && IsObjectRelationship(edge.Type)).ToList();
                if (references.Count == 0) continue;
                OfficeXmlNode container = ObjectContainer(element, root);
                bool diagram = element.Is(OfficeXmlNamespaces.Diagram, "relIds");
                // A diagram is copied whole, also when it shares only one of its parts.
                bool shared = used == null;
                foreach (OfficeXmlAttribute reference in references) {
                    if (used == null || !seen.Add((container, reference.Value))) continue;
                    if (ObjectPartOf(reference.Value) is { } part && !used.Add(PartIdentity(part))) shared = true;
                }
                bool changed = false;
                string? data = diagram ? element.Attribute(OfficeXmlNamespaces.Relationships, "dm") : null, drawing = null;
                foreach (OfficeXmlAttribute reference in references) {
                    if (!copies.TryGetValue((container, reference.Value), out string? id)) {
                        if (!shared || CopyObjectPart(package, owner, edges[reference.Value]) is not { } copied) continue;
                        copies[(container, reference.Value)] = id = copied;
                    }
                    element.SetAttribute(OfficeXmlNamespaces.Relationships, reference.LocalName, id);
                    replaced.Add(reference.Value);
                    changed = true;
                }
                if (!changed) continue;
                if (diagram && shared) drawing = CopyStoredDiagramDrawing(package, owner, element, edges);
                if (drawing != null && used != null && !PowerPointPartRef.ReferencesRelationship(root, data!)) RemoveRelationship(drawing);
                if (!separated.Contains(container)) separated.Add(container);
            }
            // The slide must not keep a second way to the part it no longer shows.
            if (used != null) {
                foreach (string id in replaced) {
                    if (!PowerPointPartRef.ReferencesRelationship(root, id)) RemoveRelationship(id);
                }
            }
            return separated;

            void RemoveRelationship(string id) {
                OfficeXmlTree tree = package.GetXml(OfficeOpcPartNames.GetRelationshipsPartName(owner));
                new OfficeXmlNode(tree, tree.Root).Children(OfficeXmlNamespaces.PackageRelationships, "Relationship").ToList()
                    .FirstOrDefault(edge => edge.Attribute("Id") == id).Remove();
            }

            string? ObjectPartOf(string id) => edges[id] is { IsExternal: false, TargetPartName: { } target } ? target : null;
        }

        // The whole alternate content around the element, otherwise the frame or the element itself.
        private static OfficeXmlNode ObjectContainer(OfficeXmlNode element, OfficeXmlNode root) {
            OfficeXmlNode container = element, frame = default;
            bool alternate = false;
            for (OfficeXmlNode node = element; node.Exists; node = node.Parent) {
                if (node.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                    container = node;
                    alternate = true;
                } else if (frame.IsNone && node.Is(OfficeXmlNamespaces.PresentationML, "graphicFrame")) {
                    frame = node;
                }
                if (node.Equals(root)) break;
            }
            // The two forms of an embedded object are inside its frame.
            return frame.Exists && (!alternate || container.IsInside(frame)) ? frame : container;
        }

        private static bool IsObjectRelationship(string type) => type is AuthoredChartRelationship or ChartExRelationship
            or EmbeddedObjectRelationshipType or PowerPointChartPart.PackageRelationshipType or Model3DRelationship or WebExtensionRelationship
            or OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "customXml"
            or OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagramData"
            or OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagramLayout"
            or OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagramQuickStyle"
            or OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagramColors";

        /// <summary>Copies the part a relationship names, with the parts below it, and returns the relationship to the copy.</summary>
        private string? CopyObjectPart(OfficeOpcEditablePackage package, string owner, OfficeOpcRelationship original) {
            bool linked = original.Type is EmbeddedObjectRelationshipType or PowerPointChartPart.PackageRelationshipType;
            if (original.IsExternal) return linked ? package.AddRelationship(owner, original.Type, original.Target, external: true) : null;
            if (original.TargetPartName is not { } target || package.GetPartName(target) is not { } source || package.GetContentType(source) is not { } type) return null;
            bool chart = original.Type is AuthoredChartRelationship or ChartExRelationship;
            string destination;
            if (original.Type.IndexOf("/diagram", StringComparison.Ordinal) < 0 && TryGetDuplicatedPartStem(owner, original.Type, type, out string stem, out string extension)) {
                destination = linked ? UniquePartName(package, type, stem + extension) : NextPartName(package, type, stem, extension);
            } else {
                destination = NextPartName(package, type,
                    PartDirectory(source) + Path.GetFileNameWithoutExtension(source).TrimEnd("0123456789".ToCharArray()), Path.GetExtension(source));
            }
            List<CopiedSlidePart> copies = PlanDuplicatedPartGraph(package, source, destination, type)
                ?? throw new InvalidDataException("The drawing payload and its relationships could not be copied.");
            string id = chart ? LegacyPptImportParts.SmallestFreeRelationshipId(package, owner) : OfficeOpcEditablePackage.RandomRelationshipId();
            WriteDuplicatedSlideParts(package, copies);
            RememberOpaqueCopies(copies);
            return package.AddRelationship(owner, original.Type, destination, id: id);
        }

        // The data of a diagram names the drawing Office stored for it by a relationship of the slide. Returns the one it had.
        private string? CopyStoredDiagramDrawing(OfficeOpcEditablePackage package, string owner, OfficeXmlNode ids, Dictionary<string, OfficeOpcRelationship> edges) {
            string? dataId = ids.Attribute(OfficeXmlNamespaces.Relationships, "dm");
            if (ReadEditablePackageRelationships(package, owner)?.FirstOrDefault(edge => edge.Id == dataId) is not { IsExternal: false, TargetPartName: { } data }
                || !package.PartExists(data)) return null;
            OfficeXmlTree model = package.GetXml(data);
            foreach (OfficeXmlNode extension in new OfficeXmlNode(model, model.Root).Children().ToList().Where(child => child.LocalName == "extLst")
                         .SelectMany(list => list.Children().ToList()).SelectMany(item => item.Children().ToList()).ToList()) {
                if (extension.LocalName == "dataModelExt" && extension.Attribute("relId") is { Length: > 0 } drawing
                    && edges.TryGetValue(drawing, out OfficeOpcRelationship? edge) && CopyObjectPart(package, owner, edge) is { } copy) {
                    extension.SetAttribute("relId", copy);
                    return drawing;
                }
            }
            return null;
        }

        // An object that shared its part with another can also have its ids. Returns the next free id, or zero when none was needed.
        private static uint SeparateShapeIds(OfficeXmlNode root, List<OfficeXmlNode> separated) {
            List<OfficeXmlNode> all = SelfAndDescendants(root, extensions: false).Where(node => node.LocalName == "cNvPr").ToList();
            uint last = all.Count == 0 ? 0U : all.Max(node => node.UInt32Attribute("id") ?? 0U), first = last;
            foreach (OfficeXmlNode container in separated) {
                var ids = new Dictionary<string, uint>(StringComparer.Ordinal);
                foreach (OfficeXmlNode properties in all.Where(node => node.IsInside(container)).ToList()) {
                    if (properties.Attribute("id") is not { } id) continue;
                    if (!ids.TryGetValue(id, out uint changed)) {
                        if (last == uint.MaxValue || !all.Any(node => node.Attribute("id") == id && !node.IsInside(container))) continue;
                        ids[id] = changed = ++last;
                    }
                    properties.SetUInt32Attribute("id", changed);
                }
                OfficeXmlNode ole = PowerPointOleMarkup.Find(container);
                if (ole.Child(OfficeXmlNamespaces.PresentationML, "pic").Exists && ole.Exists) PowerPointOleMarkup.FindForEdit(container).RemoveAttribute("spid");
            }
            return last == first || last == uint.MaxValue ? 0U : last + 1U;
        }

        internal static IEnumerable<OfficeXmlNode> SelfAndDescendants(OfficeXmlNode root, bool extensions = true) {
            var pending = new Stack<OfficeXmlNode>();
            pending.Push(root);
            while (pending.Count > 0) {
                OfficeXmlNode node = pending.Pop();
                if (!extensions && node.LocalName == "extLst") continue;
                yield return node;
                for (OfficeXmlNode child = node.LastChild; child.Exists; child = child.PreviousSibling) pending.Push(child);
            }
        }
    }
}
