using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

internal sealed partial class WordPartView {
    internal string CopyImagePart(WordPartView source, string contentType) {
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string target;
        if (ReferenceEquals(package, source.Package.OwnedPackage)) {
            target = source.PartName;
            foreach (WordPartRelationship existing in Relationships) {
                if (!existing.IsExternal && existing.Type == WordPackageView.ImageRelationshipType &&
                    string.Equals(existing.Target, target, StringComparison.OrdinalIgnoreCase)) return existing.Id;
            }
        } else {
            string extension = Path.GetExtension(source.PartName);
            target = package.FreePartName("/media/image", extension);
            using Stream sourceContent = source.OpenRead();
            package.CreateBinaryPart(target, contentType, OfficeStreamReader.ReadRemainingBytes(sourceContent));
        }
        string id = package.AddRelationship(PartName, WordPackageView.ImageRelationshipType, target,
            id: OfficeOpcEditablePackage.RandomRelationshipId());
        Package.Document?._ownedModel?.MarkChanged();
        return Added(id);
    }

    internal bool RemoveImageRelationship(string id) {
        // The relationships part is searched directly: a removal makes the list read from it out of date.
        if (!RemoveOwnedPartRelationships(Package.OwnedPackage, PartName, link => link.Attribute("Id") == id &&
            OfficeXmlNamespaces.NormalizeRelationshipType(link.Attribute("Type") ?? string.Empty) == WordPackageView.ImageRelationshipType)) return false;
        Package.Document?._ownedModel?.MarkChanged();
        _relationshipSnapshot = null;
        return true;
    }

    /// <summary>Removes a hyperlink relationship; one of another type with the id stays.</summary>
    internal void RemoveHyperlinkRelationship(string id) {
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        if (!package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(PartName))) return;
        OfficeXmlTree tree = package.GetRelationships(PartName);
        foreach (OfficeXmlNode link in new OfficeXmlNode(tree, tree.Root).Elements(OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
            if (link.Attribute("Id") != id) continue;
            if (OfficeXmlNamespaces.NormalizeRelationshipType(link.Attribute("Type") ?? string.Empty) == WordPackageView.HyperlinkRelationshipType) link.Remove();
            return;
        }
    }

    internal static bool IsInlineAssetRelationship(string type) => type is
        StandardRelationship + "image" or StandardRelationship + "chart" or StandardRelationship + "package" or
        StandardRelationship + "oleObject" or StandardRelationship + "control" or StandardRelationship + "aFChunk" or
        StandardRelationship + "diagramData" or StandardRelationship + "diagramLayout" or
        StandardRelationship + "diagramQuickStyle" or StandardRelationship + "diagramColors" or
        "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" or
        "http://schemas.microsoft.com/office/2014/relationships/chartEx";

    private const string StandardRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;

    internal void RemoveOwnedInlineAssetRelationships(HashSet<string> ids) {
        if (ids.Count == 0) return;
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        bool removed = RemoveOwnedPartRelationships(package, PartName, link =>
            link.Attribute("Id") is { } id && ids.Contains(id) && link.Attribute("Type") is { } type &&
            (type == WordPackageView.HyperlinkRelationshipType || IsInlineAssetRelationship(type)));
        if (removed) {
            Package.Document?._ownedModel?.MarkChanged();
            _relationshipSnapshot = null;
        }
    }

    internal static bool RemoveOwnedPartRelationships(OfficeOpcEditablePackage package, string? sourcePart,
        Func<OfficeXmlNode, bool> matches, bool removeEmptyRelationshipsPart = false) {
        string relationshipPart = OfficeOpcPartNames.GetRelationshipsPartName(sourcePart);
        if (!package.PartExists(relationshipPart)) return false;
        bool removed = false;
        var targets = new List<string>();
        foreach (OfficeXmlNode link in RelationshipElements(package, relationshipPart).Where(matches).ToList()) {
            if (link.Attribute("Type") != WordPackageView.HyperlinkRelationshipType &&
                InternalTarget(relationshipPart, link) is { } target) targets.Add(target);
            link.RemoveKeepingLeadingMarkup();
            removed = true;
        }
        if (removed && removeEmptyRelationshipsPart && IsEmptyRelationshipsPart(package, relationshipPart))
            package.DeletePart(relationshipPart);
        RemoveUnreferencedParts(package, targets);
        return removed;
    }

    private static bool IsEmptyRelationshipsPart(OfficeOpcEditablePackage package, string partName) {
        using var content = new MemoryStream(package.ReadPartBytes(partName), writable: false);
        var document = System.Xml.Linq.XDocument.Load(content, System.Xml.Linq.LoadOptions.PreserveWhitespace);
        var root = document.Root!;
        return root.Attributes().All(attribute => attribute.IsNamespaceDeclaration) &&
            document.Nodes().Where(node => node != root).Concat(root.Nodes())
                .All(node => node is System.Xml.Linq.XText text && string.IsNullOrWhiteSpace(text.Value));
    }

    private static void RemoveUnreferencedParts(OfficeOpcEditablePackage package, List<string> targets) {
        if (targets.Count == 0) return;
        var candidates = new Dictionary<string, string>(OfficeAsciiIgnoreCaseComparer.Instance);
        var pending = new Queue<string>(targets);
        while (pending.Count > 0) {
            string part = pending.Dequeue();
            string identity = OfficeOpcPackage.GetPartIdentity(part);
            if (candidates.ContainsKey(identity) || !package.PartExists(part)) continue;
            candidates.Add(identity, part);
            EnqueueTargets(OfficeOpcPartNames.GetRelationshipsPartName(part));
        }

        // References from every surviving part protect their entire subgraphs, even when parts are
        // shared across stories or an existing opaque package has relationships outside the document.
        var candidateRelationships = new HashSet<string>(candidates.Values
            .Select(path => OfficeOpcPackage.GetPartIdentity(OfficeOpcPartNames.GetRelationshipsPartName(path))),
            OfficeAsciiIgnoreCaseComparer.Instance);
        // Only a target that ends in a candidate's file name can protect one; resolving every other one is wasted.
        var candidateNames = new HashSet<string>(candidates.Values.Select(part => FileName(OfficeOpcPackage.GetPartIdentity(part))), OfficeAsciiIgnoreCaseComparer.Instance);
        foreach (string path in package.PartNames) {
            if (path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) &&
                !candidateRelationships.Contains(OfficeOpcPackage.GetPartIdentity(path))) EnqueueTargets(path, candidateNames);
        }

        while (pending.Count > 0) {
            string part = pending.Dequeue();
            string identity = OfficeOpcPackage.GetPartIdentity(part);
            if (!candidates.TryGetValue(identity, out string? candidate)) continue;
            candidates.Remove(identity);
            EnqueueTargets(OfficeOpcPartNames.GetRelationshipsPartName(candidate));
        }

        foreach (string part in candidates.Values) {
            package.DeletePart(OfficeOpcPartNames.GetRelationshipsPartName(part));
            package.DeletePart(part);
        }

        static string FileName(string path) => path.Substring(path.LastIndexOf('/') + 1);

        void EnqueueTargets(string path, HashSet<string>? names = null) {
            if (!package.PartExists(path)) return;
            foreach (OfficeXmlNode link in RelationshipElements(package, path)) {
                // A target with an escape, a query or another separator is resolved to be compared.
                if (names != null && link.Attribute("Target") is { } raw && raw.IndexOfAny(TargetSyntax) < 0 && !raw.EndsWith(".", StringComparison.Ordinal) &&
                    raw.Trim().Length == raw.Length && !names.Contains(FileName(raw))) continue;
                if (InternalTarget(path, link) is { } target) pending.Enqueue(target);
            }
        }
    }

    private static readonly char[] TargetSyntax = { '%', '?', '#', '\\' };

    private static IEnumerable<OfficeXmlNode> RelationshipElements(OfficeOpcEditablePackage package, string partName) {
        OfficeXmlTree tree = package.GetXml(partName);
        return new OfficeXmlNode(tree, tree.Root).Elements(OfficeXmlNamespaces.PackageRelationships, "Relationship");
    }

    private static string? InternalTarget(string relationshipPart, OfficeXmlNode relationship) {
        if (string.Equals(relationship.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) return null;
        return OfficeOpcPartNames.ResolveRelationshipTarget(relationshipPart, relationship.Attribute("Target"));
    }
}
