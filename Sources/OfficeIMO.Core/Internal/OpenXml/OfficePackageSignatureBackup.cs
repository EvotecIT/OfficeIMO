namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>
/// The signature markup a package held before a save removed it, so a save that fails can put it back. Restoring adds
/// only what is missing, which keeps every other change made to the package since.
/// </summary>
internal sealed class OfficePackageSignatureBackup {
    private readonly List<OfficeOpcRelationship> _origins = new();
    private readonly List<(string Name, string? ContentType, byte[] Content)> _parts = new();
    private OfficeXmlTree? _applicationSignature;
    private string? _applicationSignatureFollower;

    private OfficePackageSignatureBackup() { }

    internal static OfficePackageSignatureBackup Capture(OfficeOpcEditablePackage package) {
        var backup = new OfficePackageSignatureBackup();
        var visited = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
        var pending = new Queue<string>();
        foreach (OfficeOpcRelationship relationship in package.ReadRelationships(null)) {
            if (!IsOrigin(relationship)) continue;
            backup._origins.Add(relationship);
            Enqueue(null, relationship);
        }
        while (pending.Count > 0) {
            string name = pending.Dequeue();
            backup.AddPart(package, name);
            foreach (OfficeOpcRelationship relationship in package.ReadRelationships(name)) Enqueue(name, relationship);
            backup.AddPart(package, OfficeOpcPartNames.GetRelationshipsPartName(name));
        }
        if (FindApplicationProperties(package) is { } application) {
            int signature = application.FindChild(application.Root, OfficeXmlNamespaces.ExtendedProperties, "DigSig");
            if (signature != OfficeXmlTree.NoNode) {
                backup._applicationSignature = application.CopyFragment(signature);
                int next = application.NextSiblingOf(signature);
                while (next != OfficeXmlTree.NoNode && application.KindOf(next) != OfficeXmlTreeNodeKind.Element) next = application.NextSiblingOf(next);
                if (next != OfficeXmlTree.NoNode) backup._applicationSignatureFollower = application.LocalNameOf(next);
            }
        }
        return backup;

        void Enqueue(string? owner, OfficeOpcRelationship relationship) {
            if (relationship.IsExternal) return;
            string? target = OfficeOpcPartNames.ResolveRelationshipTarget(OfficeOpcPartNames.GetRelationshipsPartName(owner), relationship.Target);
            if (target != null && package.PartExists(target) && visited.Add(OfficeOpcPackage.GetPartIdentity(target))) pending.Enqueue(target);
        }
    }

    internal void Restore(OfficeOpcEditablePackage package) {
        foreach ((string name, string? contentType, byte[] content) in _parts) {
            if (package.PartExists(name)) continue;
            package.CreateBinaryPart(name, null, content);
            if (contentType != null && !string.Equals(package.GetContentType(name), contentType, StringComparison.OrdinalIgnoreCase))
                package.SetOverride(name, contentType);
        }

        // The save can give a removed origin's id to a part it adds, so an id alone doesn't show that the origin is still there.
        HashSet<string> present = new(package.ReadRelationships(null).Where(IsOrigin).Select(relationship => relationship.Id), StringComparer.Ordinal);
        if (_origins.Any(origin => !present.Contains(origin.Id))) {
            // A package can have several origins and a save removes the first, so they go back in their original order.
            OfficeXmlTree relationships = package.GetRelationships(null);
            int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship");
            while (node != OfficeXmlTree.NoNode) {
                int next = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship");
                string? id = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Id");
                if (id != null && present.Contains(id) && _origins.Any(origin => origin.Id == id)) relationships.Remove(node);
                node = next;
            }
            foreach (OfficeOpcRelationship origin in _origins)
                package.AddRelationship(null, origin.Type, origin.Target, origin.IsExternal,
                    package.HasRelationshipId(null, origin.Id) ? null : origin.Id);
        }

        if (_applicationSignature is { } signature && FindApplicationProperties(package) is { } application &&
            application.FindChild(application.Root, OfficeXmlNamespaces.ExtendedProperties, "DigSig") == OfficeXmlTree.NoNode) {
            // A save can reload the package, which then has its own namespace table.
            int copy = ReferenceEquals(signature.Namespaces, application.Namespaces)
                ? application.ImportFragment(signature, signature.Root)
                : application.ImportElement(signature, signature.Root);
            application.InsertBefore(application.Root, copy, _applicationSignatureFollower == null
                ? OfficeXmlTree.NoNode
                : application.FindChild(application.Root, OfficeXmlNamespaces.ExtendedProperties, _applicationSignatureFollower));
        }
    }

    private static bool IsOrigin(OfficeOpcRelationship relationship) => relationship.Type == OfficeOpcRelationshipTypes.DigitalSignatureOrigin;

    private void AddPart(OfficeOpcEditablePackage package, string name) {
        if (package.PartExists(name)) _parts.Add((package.GetPartName(name)!, package.GetContentType(name), package.ReadPartBytesForSave(name)));
    }

    private static OfficeXmlTree? FindApplicationProperties(OfficeOpcEditablePackage package) =>
        package.GetRelatedPartName(null, OfficeOpcRelationshipTypes.ExtendedProperties) is { } name && package.PartExists(name)
            ? package.GetXml(name) : null;
}
