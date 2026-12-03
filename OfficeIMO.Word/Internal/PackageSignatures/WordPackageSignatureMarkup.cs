using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

internal static class WordPackageSignatureMarkup {
    internal const string OriginRelationshipType = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
    internal const string SignatureContentType = "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml";
    internal const string OriginContentType = "application/vnd.openxmlformats-package.digital-signature-origin";
    private const string CertificateContentType = "application/vnd.openxmlformats-package.digital-signature-certificate";
    internal const string SignatureRelationshipType = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature";
    private const string CertificateRelationshipType = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/certificate";
    private const string ApplicationRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "extended-properties";
    private const int RelationshipsNamespace = OfficeXmlNamespaces.PackageRelationships;

    /// <param name="package">The package to remove signature markup from.</param>
    /// <param name="validateApplication">Checks the application properties before they are read.</param>
    /// <param name="firstOriginOnly">Removes the first origin and its chain only, as a document save does; a package
    /// with more origin relationships keeps the others.</param>
    internal static bool Remove(OfficeOpcEditablePackage package, Action<Stream>? validateApplication = null, bool firstOriginOnly = false) {
        var pending = new Stack<string>();
        var candidates = new Dictionary<string, string>(OfficeAsciiIgnoreCaseComparer.Instance);
        OfficeXmlNode applicationSignature = FindApplicationSignature(package, validateApplication);
        bool changed = applicationSignature.Exists;
        if (changed) applicationSignature.RemoveKeepingLeadingMarkup();
        foreach (OfficeXmlNode relationship in GetRelationships(package, null).ToArray()) {
            string? type = relationship.Attribute("Type");
            if (type == OriginRelationshipType && EnqueueTarget(null, relationship, OriginContentType)) {
                relationship.Remove();
                changed = true;
                if (firstOriginOnly) break;
            }
        }

        while (pending.Count > 0) {
            string owner = pending.Pop();
            foreach (OfficeXmlNode relationship in GetRelationships(package, owner)) {
                switch (relationship.Attribute("Type")) {
                    case SignatureRelationshipType: EnqueueTarget(owner, relationship, SignatureContentType); break;
                    case CertificateRelationshipType: EnqueueTarget(owner, relationship, CertificateContentType); break;
                }
            }
        }
        if (candidates.Count == 0) return changed;

        // A signature and an unrelated part can share a physical target. Keep the targets still reachable
        // from retained parts, including the outgoing relationships of each retained target.
        var retained = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
        KeepTargets(null);
        foreach (string owner in package.PartNames) {
            if (OfficeOpcPartNames.GetRelationshipSourceDirectory(owner) == null &&
                !candidates.ContainsKey(OfficeOpcPackage.GetPartIdentity(owner))) KeepTargets(owner);
        }
        while (pending.Count > 0) KeepTargets(pending.Pop());
        foreach (KeyValuePair<string, string> candidate in candidates) {
            if (retained.Contains(candidate.Key)) continue;
            package.DeletePart(OfficeOpcPartNames.GetRelationshipsPartName(candidate.Value));
            package.DeletePart(candidate.Value);
        }
        return changed;

        bool EnqueueTarget(string? owner, OfficeXmlNode relationship, string contentType) {
            if (ResolveTarget(owner, relationship) is not { } target || !package.PartExists(target) ||
                !string.Equals(package.GetContentType(target), contentType, StringComparison.OrdinalIgnoreCase)) return false;
            string identity = OfficeOpcPackage.GetPartIdentity(target);
            if (candidates.ContainsKey(identity)) return true;
            candidates.Add(identity, target);
            pending.Push(target);
            return true;
        }

        void KeepTargets(string? owner) {
            foreach (OfficeXmlNode relationship in GetRelationships(package, owner)) {
                if (ResolveTarget(owner, relationship) is not { } target) continue;
                string identity = OfficeOpcPackage.GetPartIdentity(target);
                if (candidates.TryGetValue(identity, out string? candidate) && retained.Add(identity)) pending.Push(candidate);
            }
        }
    }

    /// <summary>Whether the package still relates an internal digital-signature origin.</summary>
    internal static bool HasOrigin(OfficeOpcEditablePackage package) {
        foreach (OfficeXmlNode relationship in GetRelationships(package, null)) {
            if (relationship.Attribute("Type") == OriginRelationshipType && ResolveTarget(null, relationship) != null) return true;
        }
        return false;
    }

    internal static OfficeXmlNode FindApplicationSignature(OfficeOpcEditablePackage package, Action<Stream>? validate = null) {
        foreach (OfficeXmlNode relationship in GetRelationships(package, null)) {
            if (relationship.Attribute("Type") is not string type ||
                OfficeXmlNamespaces.NormalizeRelationshipType(type) != ApplicationRelationshipType ||
                ResolveTarget(null, relationship) is not { } name || !package.PartExists(name)) continue;
            if (validate != null) {
                using OfficePooledBytes content = package.ReadPart(name);
                using var input = new MemoryStream(content.Array, 0, content.Length, writable: false);
                validate(input);
            }
            OfficeXmlTree application = package.GetXml(name);
            var root = new OfficeXmlNode(application, application.Root);
            return root.Is(OfficeXmlNamespaces.ExtendedProperties, "Properties")
                ? root.Child(OfficeXmlNamespaces.ExtendedProperties, "DigSig")
                : default;
        }
        return default;
    }

    private static IEnumerable<OfficeXmlNode> GetRelationships(OfficeOpcEditablePackage package, string? owner) {
        if (!package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(owner))) yield break;
        OfficeXmlTree relationships = package.GetRelationships(owner);
        var root = new OfficeXmlNode(relationships, relationships.Root);
        foreach (OfficeXmlNode relationship in root.Children(RelationshipsNamespace, "Relationship")) yield return relationship;
    }

    private static string? ResolveTarget(string? owner, OfficeXmlNode relationship) {
        if (string.Equals(relationship.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase) ||
            relationship.Attribute("Target") is not { Length: > 0 } target) return null;
        return OfficeOpcPartNames.ResolveRelationshipTarget(OfficeOpcPartNames.GetRelationshipsPartName(owner), target);
    }
}
