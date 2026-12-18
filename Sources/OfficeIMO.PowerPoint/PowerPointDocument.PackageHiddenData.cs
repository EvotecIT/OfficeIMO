using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private void CollectPackageHiddenData(OfficeOpcEditablePackage package, OfficeHiddenDataCollector collector) {
            var edges = new List<PackageGraphRelationship>();
            if (!TryVisitPackageGraph(package, default, edges.Add)) {
                throw new InvalidDataException("The presentation has invalid package relationships.");
            }

            CollectOwnedHiddenProperties(collector);
            CollectOwnedCustomProperties(package, collector);
            CollectOwnedHiddenParts(package, edges, collector);
        }

        private void CollectOwnedHiddenProperties(OfficeHiddenDataCollector collector) {
            const string core = "/docProps/core.xml";
            const string application = "/docProps/app.xml";
            Add(core, "Author", Properties.Author, () => Properties.Author = null);
            Add(core, "Last modified by", Properties.LastModifiedBy, () => Properties.LastModifiedBy = null);
            Add(core, "Last printed", Properties.LastPrinted?.ToString("u", CultureInfo.InvariantCulture),
                () => Properties.LastPrinted = null);
            Add(core, "Revision number", Properties.Revision, () => Properties.Revision = null);
            if (ReadablePackage is not { } package ||
                FirstRelated(package, null, ExtendedPropertiesRelationshipType, out _) is not { } part) return;
            PowerPointPartRef properties = PowerPointPartRef.Package(this, part);
            OfficeXmlNode root = properties.Root;
            const int ep = OfficeXmlNamespaces.ExtendedProperties;
            AddExtended("Company", "Company");
            AddExtended("Manager", "Manager");
            AddExtended("Template", "Template");
            if (root.ChildText(ep, "TotalTime") != "0") AddExtended("TotalTime", "Total editing time (minutes)");
            AddExtended("HyperlinkBase", "Hyperlink base");

            void AddExtended(string name, string description) {
                OfficeXmlNode node = root.Child(ep, name);
                Add(application, description, node.InnerText, () => {
                    node.Remove();
                    properties.MarkEdited();
                });
            }

            void Add(string location, string name, string? value, Action remove) {
                if (!string.IsNullOrEmpty(value)) collector.Add(OfficeHiddenDataKinds.DocumentProperties, location, name, value, remove);
            }
        }

        private void CollectOwnedCustomProperties(OfficeOpcEditablePackage package, OfficeHiddenDataCollector collector) {
            const string relationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "custom-properties";
            const string custom = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
            if (FirstRelated(package, null, relationship, out string? id) is not { } part || id == null) return;
            PowerPointPartRef properties = PowerPointPartRef.Package(this, part);
            OfficeXmlNode root = properties.Root;
            if (root.IsNone) return;
            foreach (OfficeXmlNode property in root.Children().ToList()) {
                if (!property.Is(custom, "property")) continue;
                collector.Add(OfficeHiddenDataKinds.CustomProperties, "/docProps/custom.xml",
                    "Custom property '" + (property.Attribute("name") ?? string.Empty) + "'", property.InnerText, () => {
                        property.Remove();
                        properties.MarkEdited();
                    });
            }
            if (collector.Removes(OfficeHiddenDataKinds.CustomProperties) && root.FirstChild.IsNone)
                DetachHiddenPart(package, null, id, part);
        }

        private void CollectOwnedHiddenParts(OfficeOpcEditablePackage package, IReadOnlyList<PackageGraphRelationship> edges,
            OfficeHiddenDataCollector collector) {
            const string customXml = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "customXml";
            const string thumbnail = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail";
            foreach (PackageGraphRelationship edge in edges) {
                if (edge.Type == customXml && edge.Owner == PresentationPartRef.Name) {
                    collector.Add(OfficeHiddenDataKinds.CustomXml, edge.Part, "Custom XML data part",
                        ReadOwnedCustomXmlNamespace(package, edge.Part), () => DetachHiddenPart(package, edge.Owner, edge.Id, edge.Part));
                }
            }
            foreach (PackageGraphRelationship edge in edges) {
                if (edge.Type == thumbnail && edge.Owner == null) {
                    collector.Add(OfficeHiddenDataKinds.Thumbnail, edge.Part, "Document thumbnail image", null,
                        () => DetachHiddenPart(package, null, edge.Id, edge.Part));
                    break;
                }
            }

            string manifest = "/" + OfficeHiddenDataAssets.PackageManifestPath;
            if (package.PartExists(manifest)) {
                byte[] payload;
                using (Stream content = package.OpenPartContentStream(manifest, default)) payload = OfficeHiddenDataAssets.ReadAll(content);
                if (OfficeHiddenDataAssets.ProcessPackageManifest(payload, manifest, collector)) {
                    foreach (OfficeOpcRelationship link in ReadEditablePackageRelationships(package, null) ?? Array.Empty<OfficeOpcRelationship>()) {
                        if (!link.IsExternal && link.TargetPartName is { } target &&
                            OfficeAsciiIgnoreCaseComparer.Instance.Equals(PartIdentity(target), manifest)) {
                            DetachHiddenPart(package, null, link.Id, manifest);
                        }
                    }
                    if (package.PartExists(manifest)) {
                        package.DeletePart(manifest);
                        MarkPackageEdited();
                    }
                }
            }
            var referenced = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            foreach (PackageGraphRelationship edge in edges) {
                if (!package.PartExists(edge.Part) || !referenced.Add(PartIdentity(edge.Part))) continue;
                if (edge.Type == ImageRelationshipType) ReadImage(edge.Part, unused: false);
            }
            foreach (string part in package.PartNames.ToArray()) {
                if (!referenced.Contains(PartIdentity(part)) &&
                    package.GetContentType(part)?.StartsWith("image/", StringComparison.OrdinalIgnoreCase) == true) ReadImage(part, unused: true);
            }
            foreach (PackageGraphRelationship edge in edges) {
                if (edge.ContentType.EndsWith(".printerSettings", StringComparison.OrdinalIgnoreCase))
                    collector.Add(OfficeHiddenDataKinds.PrinterSettings, edge.Part, "Printer settings", null, () => {
                        if (edge.Owner is { } owner) RemoveOwnedPrinterSettingsReferences(owner, edge.Id);
                        DetachHiddenPart(package, edge.Owner, edge.Id, edge.Part);
                    });
            }

            void ReadImage(string name, bool unused) {
                byte[] bytes;
                using (Stream content = package.OpenPartContentStream(name, default)) bytes = OfficeHiddenDataAssets.ReadAll(content);
                if (OfficeHiddenDataAssets.ProcessImage(bytes, name, collector, unused) is { } replacement) {
                    package.ReplacePart(name, replacement, replacement.Length);
                    MarkPackageEdited();
                }
            }
        }

        private void DetachHiddenPart(OfficeOpcEditablePackage package, string? owner, string id, string part) {
            string rels = OfficeOpcPartNames.GetRelationshipsPartName(owner);
            if (!package.PartExists(rels)) return;
            OfficeXmlTree relationships = package.GetXml(rels);
            int node = FindRelationship(relationships, id);
            if (node == OfficeXmlTree.NoNode) return;
            relationships.Remove(node);
            InvalidatePackageRelationships();
            if (package.PartExists(part)) PruneDetachedPartGraph(package, part);
            MarkPackageEdited();
        }

        private void RemoveOwnedPrinterSettingsReferences(string owner, string relationshipId) {
            PowerPointPartRef part = PowerPointPartRef.Package(this, owner);
            var pending = new Stack<OfficeXmlNode>();
            OfficeXmlNode root = part.Root;
            if (root.Exists) pending.Push(root);
            while (pending.Count > 0) {
                OfficeXmlNode node = pending.Pop();
                if (node.IsExtensionMarkup()) continue;
                OfficeXmlAttribute[] references = node.Attributes().Where(attribute =>
                    (attribute.NamespaceUri == PowerPointUtils.RelationshipIdNamespace || attribute.NamespaceUri == "http://purl.oclc.org/ooxml/officeDocument/relationships") &&
                    attribute.Value == relationshipId).ToArray();
                if (references.Length > 0) {
                    if (node.LocalName == "printerSettings" && node != root) {
                        node.Remove();
                        part.MarkEdited();
                        continue;
                    }
                    foreach (OfficeXmlAttribute attribute in references) node.RemoveAttribute(OfficeXmlNamespaces.Relationships, attribute.LocalName);
                    part.MarkEdited();
                }
                foreach (OfficeXmlNode child in node.Children()) pending.Push(child);
            }
        }

        private static string? ReadOwnedCustomXmlNamespace(OfficeOpcEditablePackage package, string part) {
            try {
                using Stream content = package.OpenPartContentStream(part, default);
                using XmlReader reader = XmlReader.Create(content, new XmlReaderSettings {
                    DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null
                });
                return reader.MoveToContent() == XmlNodeType.Element && reader.NamespaceURI.Length != 0 ? reader.NamespaceURI : null;
            } catch (XmlException) {
                return null;
            }
        }

        private void CollectOwnedUnreferencedCommentAuthors(OfficeHiddenDataCollector collector) {
            const int p = OfficeXmlNamespaces.PresentationML;
            var classicIds = new HashSet<uint>();
            var modernIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (PowerPointSlide slide in Slides) {
                PowerPointPartRef classic = slide.PartRef.RelatedPart(ClassicCommentsRelationship);
                foreach (OfficeXmlNode comment in classic.Root.Children(p, "cm")) {
                    if (comment.UInt32Attribute("authorId") is uint id) classicIds.Add(id);
                }
                foreach (PowerPointPartRef part in ModernCommentParts(slide)) {
                    foreach (OfficeXmlNode comment in ModernReviewChildren(part.Root, "cm")) {
                        if (comment.Attribute("authorId") is { } id) modernIds.Add(id);
                        foreach (OfficeXmlNode reply in ModernReviewChildren(ModernReviewChild(comment, "replyLst"), "reply")) {
                            if (reply.Attribute("authorId") is { } replyId) modernIds.Add(replyId);
                        }
                    }
                }
            }
            PowerPointPartRef classicAuthors = PresentationPartRef.RelatedPart(ClassicAuthorsRelationship);
            foreach (OfficeXmlNode author in classicAuthors.Root.Children(p, "cmAuthor").ToList()) {
                if (author.UInt32Attribute("id") is uint id && classicIds.Contains(id)) continue;
                Record(classicAuthors, author, ClassicAuthorsRelationship);
            }
            foreach ((PowerPointPartRef part, OfficeXmlNode author) in ModernCommentAuthors().ToArray()) {
                if (author.Attribute("id") is { } id && modernIds.Contains(id)) continue;
                Record(part, author, ModernReviewAuthorsRelationship);
            }

            void Record(PowerPointPartRef part, OfficeXmlNode author, string type) =>
                collector.Add(OfficeHiddenDataKinds.PersonalIdentities, part.Name, "Comment author no comment refers to",
                    author.Attribute("name"), () => {
                        author.Remove();
                        part.MarkEdited();
                        if (EditablePackage is { } package && IsEmptyReviewContainer(part.Root) &&
                            PresentationPartRef.RelationshipIdOf(part, type) is { } relationship) {
                            DetachHiddenPart(package, PresentationPartRef.Name, relationship, part.Name);
                        }
                    });
        }
    }
}
