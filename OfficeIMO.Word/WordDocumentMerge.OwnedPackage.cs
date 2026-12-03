using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

/// <summary>The package side of a merge when both documents are held by OfficeIMO's own package.</summary>
internal sealed partial class WordDocumentMerge {

    private OfficeOpcEditablePackage SourcePackage => _sourceView.Package.OwnedPackage;
    private OfficeOpcEditablePackage DestinationPackage => _destinationView.Package.OwnedPackage;

    private readonly struct OwnedLink {
        internal OwnedLink(string id, string type, string target, bool external, string? part) {
            Id = id;
            Type = type;
            Target = target;
            External = external;
            Part = part;
        }

        internal string Id { get; }
        internal string Type { get; }
        internal string Target { get; }
        internal bool External { get; }
        internal string? Part { get; }
    }

    private static List<OwnedLink> OwnedLinks(OfficeOpcEditablePackage package, string partName) {
        var links = new List<OwnedLink>();
        if (!package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(partName))) return links;
        OfficeXmlTree relationships = package.GetRelationships(partName);
        foreach (OfficeXmlNode link in new OfficeXmlNode(relationships, relationships.Root)
                     .Children(OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
            if (link.Attribute("Id") is not { } id) continue;
            bool external = string.Equals(link.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
            string? part = external ? null : package.GetRelationshipTarget(partName, id);
            if (part != null && !package.PartExists(part)) part = null;
            links.Add(new OwnedLink(id, link.Attribute("Type") ?? string.Empty, link.Attribute("Target") ?? string.Empty, external,
                part == null ? null : package.GetPartName(part) ?? part));
        }
        return links;
    }

    private string OwnedEnsureRelationship(string relationshipId, string sourcePart, string destinationPart) {
        OwnedLink? found = null;
        foreach (OwnedLink link in OwnedLinks(SourcePackage, sourcePart)) {
            if (link.Id == relationshipId) { found = link; break; }
        }
        if (found is not { } source) return relationshipId;

        OfficeOpcEditablePackage destination = DestinationPackage;
        if (source.Part is { } part) {
            string copy = OwnedClonePart(part);
            foreach (OwnedLink link in OwnedLinks(destination, destinationPart)) {
                if (link.Part != null && string.Equals(link.Part, copy, StringComparison.OrdinalIgnoreCase)) return link.Id;
            }
            return destination.AddRelationship(destinationPart, source.Type, RelationshipTarget(destinationPart, copy),
                id: NewRelationshipId());
        }
        if (source.External || source.Type == WordPackageView.HyperlinkRelationshipType) {
            return destination.AddRelationship(destinationPart, source.Type, source.Target, external: source.External, id: NewRelationshipId());
        }
        return relationshipId;
    }

    /// <summary>A target relative to the source part's folder when the part is under it, and the absolute part name otherwise.</summary>
    private static string RelationshipTarget(string sourcePart, string part) {
        string folder = sourcePart.Substring(0, sourcePart.LastIndexOf('/') + 1);
        return part.StartsWith(folder, StringComparison.Ordinal) ? part.Substring(folder.Length) : part;
    }

    private static string NewRelationshipId() => "R" + Guid.NewGuid().ToString("N").Substring(0, 16);

    /// <summary>Copies a source part and everything it relates to, keeping its relationship ids; each part is copied once.</summary>
    private string OwnedClonePart(string sourcePart) {
        if (_ownedPartMap.TryGetValue(sourcePart, out string? existing)) return existing;
        ValidateOwnedPartCopyDepth(sourcePart);
        return OwnedCopyPart(sourcePart, depth: 0);
    }

    private void ValidateOwnedPartCopyDepth(string root) {
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var pending = new Stack<(string Part, int Depth)>();
        pending.Push((root, 0));
        while (pending.Count > 0) {
            (string part, int depth) = pending.Pop();
            if (!visited.Add(part)) continue;
            if (depth >= MaximumPartCopyDepth)
                throw new InvalidDataException($"Word package part dependencies exceed the supported limit of {MaximumPartCopyDepth} levels.");
            List<OwnedLink> links = OwnedLinks(SourcePackage, part);
            for (int index = links.Count - 1; index >= 0; index--) {
                if (links[index].Part is { } child) pending.Push((child, depth + 1));
            }
        }
    }

    private string OwnedCopyPart(string sourcePart, int depth) {
        if (depth >= MaximumPartCopyDepth)
            throw new InvalidDataException($"Word package part dependencies exceed the supported limit of {MaximumPartCopyDepth} levels.");
        OfficeOpcEditablePackage source = SourcePackage;
        OfficeOpcEditablePackage destination = DestinationPackage;
        string target = FreePartName(destination, sourcePart);
        _ownedPartMap[sourcePart] = target;

        string? contentType = source.GetContentType(sourcePart);
        string extension = Path.GetExtension(target).TrimStart('.');
        if (contentType != null && extension.Length != 0 && !IsXmlContentType(contentType) && destination.GetContentType(target) == null) {
            destination.AddDefaultContentType(extension, contentType);
        }
        destination.CreateBinaryPart(target, contentType == null || destination.GetContentType(target) == contentType ? null : contentType,
            source.ReadPartBytes(sourcePart));
        if (source.GetParsedXml(sourcePart) is { } sourceTree) {
            OfficeXmlTree copy = destination.GetXml(target);
            WordPackageView.CopyGridNormalizationState(new OfficeXmlNode(sourceTree, sourceTree.Root), new OfficeXmlNode(copy, copy.Root));
        }
        if (contentType == HeaderContentType || contentType == FooterContentType) _ownedImportedStories.Add(target);

        foreach (OwnedLink link in OwnedLinks(source, sourcePart)) {
            if (link.Part is { } child) {
                string copied = _ownedPartMap.TryGetValue(child, out string? mapped) ? mapped : OwnedCopyPart(child, depth + 1);
                destination.AddRelationship(target, link.Type, RelationshipTarget(target, copied), id: link.Id);
            } else {
                destination.AddRelationship(target, link.Type, link.Target, external: link.External, id: link.Id);
            }
        }
        return target;
    }

    private static bool IsXmlContentType(string contentType) =>
        contentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase) || contentType.EndsWith("/xml", StringComparison.OrdinalIgnoreCase);

    /// <summary>The source part's name when the destination doesn't have it, otherwise the name with the next free number.</summary>
    private static string FreePartName(OfficeOpcEditablePackage package, string partName) {
        if (!package.PartExists(partName)) return partName;
        int slash = partName.LastIndexOf('/');
        int dot = partName.LastIndexOf('.');
        if (dot < slash) dot = partName.Length;
        string stem = partName.Substring(0, dot).TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9');
        if (stem.Length <= slash + 1) stem = partName.Substring(0, dot);
        string extension = partName.Substring(dot);
        for (int index = 1; ; index++) {
            string candidate = stem + index.ToString(CultureInfo.InvariantCulture) + extension;
            if (!package.PartExists(candidate)) return candidate;
        }
    }

    private const string HeaderContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
    private const string FooterContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";

    private IEnumerable<OfficeXmlNode> OwnedImportedHeaderFooterRoots() {
        foreach (string part in _ownedImportedStories) {
            OfficeXmlTree tree = DestinationPackage.GetXml(part);
            yield return new OfficeXmlNode(tree, tree.Root);
        }
    }

    private WordPartView OwnedEnsureDestinationStory(string relationship) {
        switch (relationship) {
            case WordPackageView.FootnotesRelationshipType:
                return _destinationView.FirstPart(relationship) ?? _destinationView.AddNotesPart("footnotes", relationship);
            case WordPackageView.EndnotesRelationshipType:
                return _destinationView.FirstPart(relationship) ?? _destinationView.AddNotesPart("endnotes", relationship);
            case WordPackageView.CommentsRelationshipType:
                WordComment.GetCommentRoot(_destination, extended: false, create: true);
                break;
            case CommentsExtendedRelationship:
                WordComment.GetCommentRoot(_destination, extended: true, create: true);
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(relationship));
        }
        return WordPackageView.For(_destination).Main!.FirstPart(relationship)
            ?? throw new InvalidOperationException("The destination story part could not be created.");
    }

    /// <summary>Gives the first imported section its own empty header or footer where the destination has one it would inherit.</summary>
    private void OwnedPreventDestinationHeaderFooterInheritance(OfficeXmlNode destinationBody, OfficeXmlNode firstSourceSection) {
        foreach (string type in new[] { "default", "even", "first" }) {
            Ensure("headerReference", "header", "hdr", HeaderContentType);
            Ensure("footerReference", "footer", "ftr", FooterContentType);

            void Ensure(string referenceName, string name, string rootName, string contentType) {
                if (!HasReference(WordXmlNodes.Descendants(destinationBody), referenceName, type) ||
                    HasChildReference(firstSourceSection, referenceName, type)) return;
                OfficeOpcEditablePackage package = DestinationPackage;
                string part = FreePartName(package, "/word/" + name + "1.xml");
                OfficeXmlTree tree = package.CreateXmlPart(part, contentType, W, rootName);
                tree.Append(tree.Root, tree.CreateElement(W, "p"));
                string mainPart = _destinationView.PartName;
                string id = package.AddRelationship(mainPart, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + name,
                    RelationshipTarget(mainPart, part), id: NewRelationshipId());
                OfficeXmlNode reference = firstSourceSection.CreateElement(W, referenceName);
                reference.SetAttribute(W, "type", type);
                reference.SetAttribute(OfficeXmlNamespaces.Relationships, "id", id);
                OfficeXmlNode anchor = default;
                foreach (OfficeXmlNode child in firstSourceSection.Children()) {
                    if (child.Is(W, "headerReference") || referenceName == "footerReference" && child.Is(W, "footerReference")) continue;
                    anchor = child;
                    break;
                }
                firstSourceSection.InsertBefore(reference, anchor);
            }
        }

        static bool HasChildReference(OfficeXmlNode section, string referenceName, string type) {
            foreach (OfficeXmlNode node in section.Children(W, referenceName)) {
                if (node.Attribute(W, "type") == type) return true;
            }
            return false;
        }

        static bool HasReference(IEnumerable<OfficeXmlNode> nodes, string referenceName, string type) {
            foreach (OfficeXmlNode node in nodes) {
                if (node.Is(W, referenceName) && node.Attribute(W, "type") == type) return true;
            }
            return false;
        }
    }

    private void OwnedMergeImportedNamespaces() {
        // A fresh view: the import can have created story parts after the merge's own view read its relationships.
        WordPartView destinationView = WordPackageView.For(_destination).Main!;
        MergeOwnedNamespaces(_sourceView.Root, destinationView.Root);
        foreach (string relationship in new[] {
                     WordPackageView.StylesRelationshipType, WordPackageView.NumberingRelationshipType, WordPackageView.FootnotesRelationshipType,
                     WordPackageView.EndnotesRelationshipType, WordPackageView.CommentsRelationshipType, CommentsExtendedRelationship
                 }) {
            if (_sourceView.FirstPart(relationship) is { } source && destinationView.FirstPart(relationship) is { } destination) {
                MergeOwnedNamespaces(source.Root, destination.Root);
            }
        }
    }

    /// <summary>Declares on the destination element the namespaces the source element declares and it lacks; returns every declared prefix.</summary>
    private static HashSet<string> DeclareOwnedNamespaces(OfficeXmlNode source, OfficeXmlNode destination) {
        var declared = new HashSet<string>(StringComparer.Ordinal);
        foreach (KeyValuePair<string, string> declaration in NamespaceDeclarations(destination)) declared.Add(declaration.Key);
        foreach (KeyValuePair<string, string> declaration in NamespaceDeclarations(source)) {
            if (declared.Add(declaration.Key)) destination.DeclareNamespace(declaration.Key, declaration.Value);
        }
        return declared;
    }

    /// <summary>The prefixed namespace declarations written on the element itself.</summary>
    private static List<KeyValuePair<string, string>> NamespaceDeclarations(OfficeXmlNode element) {
        var declarations = new List<KeyValuePair<string, string>>();
        if (element.Tree is not { } tree) return declarations;
        int count = tree.AttributeCountOf(element.Node);
        for (int index = 0; index < count; index++) {
            tree.GetAttributeAt(element.Node, index, out int namespaceId, out string prefix, out string uri);
            if (namespaceId == OfficeXmlNamespaces.Xmlns && prefix != "xmlns") declarations.Add(new KeyValuePair<string, string>(prefix, uri));
        }
        return declarations;
    }

    /// <summary>Declares the source root's namespaces on the destination root and carries over the ignorable prefixes it declares.</summary>
    private static void MergeOwnedNamespaces(OfficeXmlNode source, OfficeXmlNode destination) {
        if (source.IsNone || destination.IsNone) return;
        HashSet<string> declared = DeclareOwnedNamespaces(source, destination);

        string? sourceIgnorable = source.Attribute(OfficeXmlNamespaces.MarkupCompatibility, "Ignorable");
        if (string.IsNullOrWhiteSpace(sourceIgnorable)) return;
        var ignorable = (destination.Attribute(OfficeXmlNamespaces.MarkupCompatibility, "Ignorable") ?? string.Empty)
            .Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).ToList();
        bool changed = false;
        foreach (string prefix in sourceIgnorable!.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) {
            if (!ignorable.Contains(prefix) && declared.Contains(prefix)) {
                ignorable.Add(prefix);
                changed = true;
            }
        }
        if (changed) destination.SetAttribute(OfficeXmlNamespaces.MarkupCompatibility, "Ignorable", string.Join(" ", ignorable));
    }
}
