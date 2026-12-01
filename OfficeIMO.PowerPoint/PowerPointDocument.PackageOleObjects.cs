using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private int _lastEmbeddedObjectNumber;

        internal string? TryAddPackageOlePart(string slide, string contentType, byte[] data) {
            if (EditablePackage is not { } package) return null;

            string folder = slide.Substring(0, slide.LastIndexOf('/') + 1);
            string stem = folder + "embeddings/embeddedObject";
            int number = _lastEmbeddedObjectNumber;
            string name;
            do {
                number++;
                name = stem + (number == 1 ? string.Empty : number.ToString(CultureInfo.InvariantCulture)) + ".bin";
            } while (package.PartExists(name));

            package.CreateBinaryPart(name, null, data);
            string? declared = package.GetContentType(name);
            if (declared == null) package.AddDefaultContentType("bin", contentType);
            else if (!string.Equals(declared, contentType, StringComparison.OrdinalIgnoreCase)) package.SetOverride(name, contentType);

            string id;
            try {
                id = package.AddRelationship(slide, EmbeddedObjectRelationshipType, name,
                    id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
            } catch {
                package.DeletePart(name);
                throw;
            }
            _lastEmbeddedObjectNumber = number;
            InvalidatePackageRelationships();
            MarkPackageEdited();
            return id;
        }

        internal string? TryAddPackageOleLink(string slide, Uri target) {
            if (EditablePackage is not { } package) return null;
            long next = 1;
            string id = ReserveSlideRelationshipId(ReadPackageRelationshipIds(package.GetRelationships(slide)), ref next);
            package.AddRelationship(slide, EmbeddedObjectRelationshipType, target.OriginalString, external: true, id: id);
            InvalidatePackageRelationships();
            MarkPackageEdited();
            return id;
        }
        internal bool TryUpdatePackageOleStorage(PowerPointPartRef owner, PowerPointPartRef payload, OfficeXmlNode element, byte[] data) {
            if (EditablePackage is not { } package) return false;
            string id = element.Attribute(OfficeXmlNamespaces.Relationships, "id")
                ?? throw new InvalidOperationException("The OLE object has no embedded-part relationship.");
            bool shared = owner.Root.ContentDescendants(OfficeXmlNamespaces.PresentationML, "oleObj").Any(candidate =>
                candidate != element && candidate.Attribute(OfficeXmlNamespaces.Relationships, "id") is { } candidateId &&
                owner.TryGetRelationship(candidateId, out PowerPointRelationship edge) && edge.TargetPart.Equals(payload));
            if (shared || HasOtherPackageOleOwners(package, owner.Name, payload.Name)) {
                string replacement = TryAddPackageOlePart(owner.Name, payload.ContentType!, data)!;
                element.SetAttribute(OfficeXmlNamespaces.Relationships, "id", replacement);
                owner.MarkEdited();
                owner.RemoveRelationshipIfUnused(id, owner, deleteDetachedGraph: true);
            } else {
                payload.ReplaceBytes(data);
            }
            _rootedAuthoringTargets = true;
            return true;
        }

        private bool HasOtherPackageOleOwners(OfficeOpcEditablePackage package, string owner, string payload) {
            string payloadName = PackageGraphPartName(package, payload);
            if (HasRelationshipTo(string.Empty)) return true;
            string ownerIdentity = PartIdentity(owner);
            foreach (string source in package.PartNames) {
                if (source.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(PartIdentity(source), ownerIdentity, StringComparison.OrdinalIgnoreCase)) continue;
                if (HasRelationshipTo(source)) return true;
            }
            return false;

            bool HasRelationshipTo(string source) => RelationshipsOf(package, source)
                .Any(edge => string.Equals(edge.Target, payloadName, StringComparison.OrdinalIgnoreCase));
        }

        internal bool TryUpdatePackageOleLink(string owner, string id, Uri target) {
            if (EditablePackage is not { } package) return false;
            OfficeXmlTree relationships = package.GetRelationships(owner);
            int node = FindRelationship(relationships, id);
            if (node == OfficeXmlTree.NoNode ||
                !string.Equals(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) {
                throw new InvalidOperationException("The OLE object is embedded rather than linked.");
            }
            relationships.SetAttribute(node, OfficeXmlNamespaces.None, "Target", target.OriginalString);
            // Replacement keeps the existing identifier and follows the other relationships.
            relationships.RemoveKeepingAdjacentMarkup(node);
            relationships.InsertAfterAdjacentMarkup(relationships.Root, node, OfficeXmlTree.NoNode);
            InvalidatePackageRelationships();
            MarkPackageEdited();
            _rootedAuthoringTargets = true;
            return true;
        }
    }
}
