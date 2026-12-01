using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const int ClassicCommentNamespace = OfficeXmlNamespaces.PresentationML;
        private const string ClassicCommentsRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments";
        private const string ClassicAuthorsRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "commentAuthors";
        private (OfficeXmlTree Relationships, int Version, OfficeXmlNode Root)? _classicCommentAuthors;
        private (OfficeOpcEditablePackage Package, bool Readable)? _classicCommentReadPackage;
#if NET8_0
        private HashSet<string>? _assembledRelationshipParts;
#endif

        private IReadOnlyList<PowerPointClassicComment>? TryReadClassicComments(PowerPointSlide slide) {
            if (ReadablePackage is not { } package) return null;
            if (slide.OwnerDocument != this || slide.RemovedFromPackage) {
                throw new ArgumentException("The slide does not belong to this presentation.", nameof(slide));
            }
            if (slide.PackagePartName is not { } slidePart || GetPackageSlideEntry(slidePart) == null) return null;
            if (!TryGetClassicCommentPart(package, slidePart, ClassicCommentsRelationship, "cmLst",
                out string? partName, out OfficeXmlNode root)) return null;
            if (partName == null) return Array.Empty<PowerPointClassicComment>();
#if NET8_0
            // The .NET 8 SDK package reader omits relationships stored as OPC pieces. Keep that view until the
            // relationships or comments are edited. The assembled graph stays available for editing and saving.
            if (_assembledRelationshipParts is { } assembled && root.Tree is { IsChanged: false }) {
                string relationships = OfficeOpcPartNames.GetRelationshipsPartName(slidePart);
                if (assembled.Contains(PartIdentity(relationships)) && package.GetParsedXml(relationships) is { IsChanged: false }) {
                    return Array.Empty<PowerPointClassicComment>();
                }
            }
#endif
            var comments = new List<PowerPointClassicComment>();
            foreach (OfficeXmlNode comment in root.Children(ClassicCommentNamespace, "cm")) {
                if (IsClassicCommentMarkup(comment))
                    comments.Add(new PowerPointClassicComment(this, slide, partName, comment));
            }
            return comments;
        }

        private bool CanReadClassicCommentsInPackage(OfficeOpcEditablePackage package) {
            if (_classicCommentReadPackage is { } checkedPackage && checkedPackage.Package == package) return checkedPackage.Readable;
            // The editable ZIP catalog survives commits that release the original read-only package.
            bool readable = _loadedPackage is { } loaded
                ? !loaded.HasDuplicateContentTypes
                : !package.PartNames.Any(OfficeOpcPieceAssembler.HasPieceSuffix) && HasUniqueContentTypeEntries(package.ContentTypes);
            _classicCommentReadPackage = (package, readable);
            return readable;
        }

        internal bool TryReadClassicCommentAuthor(uint? authorId, out PowerPointCommentAuthor? author) {
            author = null;
            if (ReadablePackage is not { } package || !TryGetClassicAuthorRoot(package, out OfficeXmlNode authors)) return false;
            foreach (OfficeXmlNode entry in authors.Children(ClassicCommentNamespace, "cmAuthor")) {
                string? id = entry.Attribute("id");
                if (!IsClassicCommentMarkup(entry)) continue;
                if (id != null ? XmlConvert.ToUInt32(id) != authorId : authorId.HasValue) continue;
                author = PowerPointCommentAuthor.FromImportedClassic(entry.Attribute("name") ?? "Unknown", entry.Attribute("initials"));
                return true;
            }
            author = new PowerPointCommentAuthor("Unknown");
            return true;
        }

        private static bool IsClassicCommentMarkup(OfficeXmlNode element) =>
            element.Tree is { } tree && tree.UriIdOf(element.Node) == tree.UriIdOf(tree.Root);

        private bool TryGetClassicAuthorRoot(OfficeOpcEditablePackage package, out OfficeXmlNode root) {
            root = default;
            if ((_packageSlideEntries?.Main ?? FirstRelated(package, null, OfficeOpcPackage.OfficeDocumentRelationshipType, out _)) is not { } main) return false;
            string partName = OfficeOpcPartNames.GetRelationshipsPartName(main);
            if (!package.PartExists(partName)) return true;
            if (GetPackageXml(partName) is not { } relationships) return false;
            if (_classicCommentAuthors is { } cached && cached.Relationships == relationships && cached.Version == relationships.Version) {
                root = cached.Root;
                return true;
            }

            // The parsed relationship list is shared by every author's lookup until this presentation's links change.
            if (!TryGetClassicCommentPart(package, main, ClassicAuthorsRelationship, "cmAuthorLst", out _, out root)) return false;
            _classicCommentAuthors = (relationships, relationships.Version, root);
            return true;
        }

        private bool TryGetClassicCommentPart(OfficeOpcEditablePackage package, string owner, string relationship, string rootName,
            out string? partName, out OfficeXmlNode root) {
            partName = null;
            root = default;
            try {
                IReadOnlyList<OfficeOpcRelationship>? edges = ReadEditablePackageRelationships(package, owner, strictXml: true, requireTransitionalTypes: !_strictSource);
                return edges != null && TryFindClassicCommentPart(package, edges, relationship, rootName, out partName, out root, ignoreNullTarget: true);
            } catch (Exception exception) when (exception is XmlException or InvalidDataException or FormatException) {
                return false;
            }
        }

        private bool TryFindClassicCommentPart(OfficeOpcEditablePackage package, IReadOnlyList<OfficeOpcRelationship> edges,
            string relationship, string rootName, out string? partName, out OfficeXmlNode root, bool ignoreNullTarget = false) {
            partName = null;
            root = default;
            foreach (OfficeOpcRelationship edge in edges) {
                if (edge.Type != relationship || edge.IsExternal) continue;
                bool nullTarget = string.Equals(edge.Target, "NULL", StringComparison.OrdinalIgnoreCase);
                if (nullTarget && ignoreNullTarget) continue;
                if (partName != null || nullTarget ||
                    edge.TargetPartName is not { } target || package.GetPartName(target) is not { } stored ||
                    stored.IndexOf('%') >= 0 || target.IndexOf('%') >= 0 ||
                    package.GetContentType(stored) is not { } contentType || !MatchesSubtypeSavePart(relationship, contentType) ||
                    GetPackageXml(stored) is not { } tree) return false;
                root = new OfficeXmlNode(tree, tree.Root);
                if (!root.Is(ClassicCommentNamespace, rootName)) return false;
                partName = stored;
            }
            return true;
        }
    }
}
