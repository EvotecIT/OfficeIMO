using System.Security.Cryptography;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Internal;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>An embedded package, OLE or ActiveX part reached through one relationship of OfficeIMO's own package.</summary>
        private sealed class OwnedPayload {
            internal OwnedPayload(string? ownerPart, string relationshipId, string partName, OfficeEmbeddedPayloadKind kind) {
                OwnerPart = ownerPart;
                RelationshipId = relationshipId;
                PartName = partName;
                Kind = kind;
            }

            internal string? OwnerPart { get; }
            internal string RelationshipId { get; }
            internal string PartName { get; }
            internal OfficeEmbeddedPayloadKind Kind { get; }
            internal string OwnerPartUri => OwnerPart ?? "/";
            internal string Id => OwnerPartUri + "#" + RelationshipId;
        }

        private const string PayloadRelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        /// <summary>Lists the payload parts every relationship of the package graph reaches, ordered by owner and relationship id.</summary>
        private static List<OwnedPayload> FindOwnedPayloads(WordPackageModel model) {
            OfficeOpcEditablePackage package = model.Package;
            var payloads = new List<OwnedPayload>();
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var pending = new Queue<string?>();
            pending.Enqueue(null);
            while (pending.Count > 0) {
                string? owner = pending.Dequeue();
                if (!package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(owner))) continue;
                OfficeXmlTree relationships = package.GetRelationships(owner);
                foreach (OfficeXmlNode link in new OfficeXmlNode(relationships, relationships.Root)
                             .Children(OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                    if (string.Equals(link.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase) ||
                        link.Attribute("Id") is not { } id || package.GetRelationshipTarget(owner, id) is not { } part ||
                        !package.PartExists(part)) continue;
                    if (ClassifyPayload(link.Attribute("Type"), part, package.GetContentType(part)) is { } kind) {
                        payloads.Add(new OwnedPayload(owner, id, package.GetPartName(part) ?? part, kind));
                    }
                    if (visited.Add(part)) pending.Enqueue(part);
                }
            }

            return payloads
                .OrderBy(static payload => payload.OwnerPartUri, StringComparer.OrdinalIgnoreCase)
                .ThenBy(static payload => payload.RelationshipId, StringComparer.Ordinal)
                .ToList();
        }

        private static OfficeEmbeddedPayloadKind? ClassifyPayload(string? relationshipType, string partName, string? contentType) {
            string type = relationshipType == null ? string.Empty : OfficeXmlNamespaces.NormalizeRelationshipType(relationshipType);
            contentType ??= string.Empty;
            if (type == WordPartView.PackageRelationshipType) return OfficeEmbeddedPayloadKind.EmbeddedPackage;
            if (type == OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "oleObject" ||
                contentType.IndexOf("oleObject", StringComparison.OrdinalIgnoreCase) >= 0) return OfficeEmbeddedPayloadKind.OleObject;
            if (partName.IndexOf("/activeX/", StringComparison.OrdinalIgnoreCase) >= 0 ||
                contentType.IndexOf("activeX", StringComparison.OrdinalIgnoreCase) >= 0) return OfficeEmbeddedPayloadKind.ActiveX;
            if (partName.IndexOf("/embeddings/", StringComparison.OrdinalIgnoreCase) >= 0) return OfficeEmbeddedPayloadKind.Other;
            return null;
        }

        private static OwnedPayload FindOwnedPayload(WordPackageModel model, string id) {
            ArgumentException.ThrowIfNullOrWhiteSpace(id);
            return FindOwnedPayloads(model).FirstOrDefault(payload => string.Equals(payload.Id, id, StringComparison.Ordinal))
                ?? throw new KeyNotFoundException($"Embedded package payload '{id}' was not found.");
        }

        private static OfficeEmbeddedPayloadInfo DescribeOwnedPayload(WordPackageModel model, OwnedPayload payload, bool includeSha256) {
            byte[] content = model.Package.ReadPartBytes(payload.PartName);
            string? sha256 = null;
            if (includeSha256) {
                using SHA256 sha = SHA256.Create();
                sha256 = OfficeRuntimeCompatibility.ToHexString(sha.ComputeHash(content)).ToLowerInvariant();
            }
            return new OfficeEmbeddedPayloadInfo(payload.Id, payload.Kind, payload.OwnerPartUri, payload.RelationshipId,
                payload.PartName, model.Package.GetContentType(payload.PartName) ?? string.Empty,
                Path.GetFileName(payload.PartName.Replace('/', Path.DirectorySeparatorChar)), content.LongLength, sha256);
        }

        private static byte[] ReadOwnedPayload(WordPackageModel model, OwnedPayload payload, long? maxBytes) {
            using Stream stream = model.Package.OpenPartRead(payload.PartName);
            return OfficeStreamReader.ReadAllBytes(stream, maxBytes);
        }

        private void ReplaceOwnedPayload(WordPackageModel model, OwnedPayload payload, byte[] data) {
            if (data == null || data.Length == 0) throw new ArgumentException("Payload data cannot be empty.", nameof(data));
            if (IsOwnedReadOnly) throw new IOException("Cannot modify readonly container");
            model.Package.ReplacePart(payload.PartName, data, data.Length);
            model.MarkChanged();
        }

        /// <summary>Removes the OLE object and control markup that references the payload, then the relationship and the part.</summary>
        private void RemoveOwnedPayload(WordPackageModel model, OwnedPayload payload) {
            if (IsOwnedReadOnly) throw new IOException("Cannot modify readonly container");
            if (payload.OwnerPart != null && IsXmlPart(model.Package.GetContentType(payload.OwnerPart))) {
                OfficeXmlTree tree = model.Package.GetXml(payload.OwnerPart);
                OfficeXmlNode root = new(tree, tree.Root);
                var targets = new List<OfficeXmlNode>();
                foreach (OfficeXmlNode node in root.DescendantElements()) {
                    if (!ReferencesRelationship(node, payload.RelationshipId)) continue;
                    OfficeXmlNode target = KnownPayloadReferenceRoot(node);
                    if (target.IsNone) {
                        throw new InvalidOperationException(
                            $"The payload relationship '{payload.RelationshipId}' is referenced by unsupported element '{node.LocalName}'. Replace or extract the payload instead of removing it.");
                    }
                    targets.Add(target);
                }
                if (targets.Count > 0 && ReferenceEquals(tree, model.Document)) WordOwnedEdits.PrepareBodyEdit(model);
                foreach (OfficeXmlNode target in targets) {
                    if (target.Parent.Exists) target.Remove();
                }
                foreach (OfficeXmlNode container in root.DescendantElements().Where(IsEmptyPayloadContainer).ToList()) {
                    container.Remove();
                }
            }

            WordPartView.RemoveOwnedPartRelationships(model.Package, payload.OwnerPart,
                link => link.Attribute("Id") == payload.RelationshipId);
            model.MarkChanged();
        }

        private static bool IsXmlPart(string? contentType) =>
            contentType != null && (contentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase) ||
                contentType.EndsWith("/xml", StringComparison.OrdinalIgnoreCase));

        private static bool ReferencesRelationship(OfficeXmlNode node, string relationshipId) {
            foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                if (attribute.NamespaceUri == PayloadRelationshipNamespace && attribute.Value == relationshipId) return true;
            }
            return false;
        }

        private static OfficeXmlNode KnownPayloadReferenceRoot(OfficeXmlNode node) {
            if (string.Equals(node.LocalName, "oleObject", StringComparison.OrdinalIgnoreCase)) {
                for (OfficeXmlNode ancestor = node.Parent; ancestor.Exists; ancestor = ancestor.Parent) {
                    if (string.Equals(ancestor.LocalName, "object", StringComparison.OrdinalIgnoreCase)) return ancestor;
                }
                return node;
            }
            return string.Equals(node.LocalName, "object", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(node.LocalName, "control", StringComparison.OrdinalIgnoreCase) ? node : default;
        }

        private static bool IsEmptyPayloadContainer(OfficeXmlNode node) =>
            !HasChildElement(node) &&
            (string.Equals(node.LocalName, "oleObjects", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(node.LocalName, "controls", StringComparison.OrdinalIgnoreCase));

        private static bool HasChildElement(OfficeXmlNode node) {
            foreach (OfficeXmlNode _ in node.Children()) return true;
            return false;
        }
    }
}
