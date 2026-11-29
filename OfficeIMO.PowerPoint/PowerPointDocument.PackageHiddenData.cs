using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private OfficeHiddenDataReport? TryInspectPackageHiddenData() {
            if (ReadablePackage is not { } package) return null;
            var edges = new List<PackageGraphRelationship>();
            if (!TryVisitPackageGraph(package, default, edges.Add)) return null;

            var collector = new OfficeHiddenDataCollector("PowerPoint", removal: null);
            CollectPowerPointComments(collector);
            CollectPowerPointHiddenContent(collector);
            CollectPowerPointSpeakerNotes(collector);
            CollectPowerPointIdentities(collector);
            CollectOwnedHiddenProperties(collector);
            CollectOwnedCustomProperties(package, collector);
            CollectOwnedHiddenParts(package, edges, collector);
            return collector.Build();
        }

        private void CollectOwnedHiddenProperties(OfficeHiddenDataCollector collector) {
            const string core = "/docProps/core.xml";
            const string application = "/docProps/app.xml";
            Add(core, "Author", Properties.Creator);
            Add(core, "Last modified by", Properties.LastModifiedBy);
            Add(core, "Last printed", Properties.LastPrinted?.ToString("u", CultureInfo.InvariantCulture));
            Add(core, "Revision number", Properties.Revision);
            if (ReadablePackage is not { } package ||
                FirstRelated(package, null, ExtendedPropertiesRelationshipType, out _) is not { } part) return;
            OfficeXmlNode root = PowerPointPartRef.Package(this, part).Root;
            const int ep = OfficeXmlNamespaces.ExtendedProperties;
            Add(application, "Company", root.ChildText(ep, "Company"));
            Add(application, "Manager", root.ChildText(ep, "Manager"));
            Add(application, "Template", root.ChildText(ep, "Template"));
            string? minutes = root.ChildText(ep, "TotalTime");
            if (minutes != "0") Add(application, "Total editing time (minutes)", minutes);
            Add(application, "Hyperlink base", root.ChildText(ep, "HyperlinkBase"));

            void Add(string location, string name, string? value) {
                if (!string.IsNullOrEmpty(value)) collector.Add(OfficeHiddenDataKind.DocumentProperties, location, name, value);
            }
        }

        private void CollectOwnedCustomProperties(OfficeOpcEditablePackage package, OfficeHiddenDataCollector collector) {
            const string relationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "custom-properties";
            if (FirstRelated(package, null, relationship, out _) is not { } part) return;
            OfficeXmlNode root = PowerPointPartRef.Package(this, part).Root;
            foreach (OfficeXmlNode property in root.Children()) {
                if (!property.Is("http://schemas.openxmlformats.org/officeDocument/2006/custom-properties", "property")) continue;
                collector.Add(OfficeHiddenDataKind.CustomProperties, "/docProps/custom.xml",
                    "Custom property '" + (property.Attribute("name") ?? string.Empty) + "'", property.InnerText);
            }
        }

        private void CollectOwnedHiddenParts(OfficeOpcEditablePackage package, IReadOnlyList<PackageGraphRelationship> edges,
            OfficeHiddenDataCollector collector) {
            const string customXml = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "customXml";
            const string thumbnail = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail";
            foreach (PackageGraphRelationship edge in edges) {
                if (edge.Type == customXml && edge.Owner == PresentationPartRef.Name) {
                    collector.Add(OfficeHiddenDataKind.CustomXml, edge.Part, "Custom XML data part", ReadOwnedCustomXmlNamespace(package, edge.Part));
                }
            }
            foreach (PackageGraphRelationship edge in edges) {
                if (edge.Type == thumbnail && edge.Owner == null) {
                    collector.Add(OfficeHiddenDataKind.Thumbnail, edge.Part, "Document thumbnail image");
                    break;
                }
            }

            string manifest = "/" + OfficeHiddenDataAssets.PackageManifestPath;
            if (package.PartExists(manifest)) {
                using Stream content = package.OpenPartContentStream(manifest, default);
                OfficeHiddenDataAssets.ProcessPackageManifest(OfficeHiddenDataAssets.ReadAll(content), manifest, collector);
            }
            var referenced = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            foreach (PackageGraphRelationship edge in edges) {
                if (!referenced.Add(PartIdentity(edge.Part))) continue;
                if (edge.Type == ImageRelationshipType) ReadImage(edge.Part, unused: false);
            }
            foreach (string part in package.PartNames) {
                if (!referenced.Contains(PartIdentity(part)) &&
                    package.GetContentType(part)?.StartsWith("image/", StringComparison.OrdinalIgnoreCase) == true) ReadImage(part, unused: true);
            }
            foreach (PackageGraphRelationship edge in edges) {
                if (edge.ContentType.EndsWith(".printerSettings", StringComparison.OrdinalIgnoreCase))
                    collector.Add(OfficeHiddenDataKind.PrinterSettings, edge.Part, "Printer settings");
            }

            void ReadImage(string name, bool unused) {
                using Stream content = package.OpenPartContentStream(name, default);
                OfficeHiddenDataAssets.ProcessImage(OfficeHiddenDataAssets.ReadAll(content), name, collector, unused);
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
            foreach (OfficeXmlNode author in classicAuthors.Root.Children(p, "cmAuthor")) {
                if (author.UInt32Attribute("id") is uint id && classicIds.Contains(id)) continue;
                Record(classicAuthors.Name, author);
            }
            foreach ((PowerPointPartRef part, OfficeXmlNode author) in ModernCommentAuthors()) {
                if (author.Attribute("id") is { } id && modernIds.Contains(id)) continue;
                Record(part.Name, author);
            }

            void Record(string location, OfficeXmlNode author) =>
                collector.Add(OfficeHiddenDataKind.PersonalIdentities, location, "Comment author no comment refers to", author.Attribute("name"));
        }
    }
}
