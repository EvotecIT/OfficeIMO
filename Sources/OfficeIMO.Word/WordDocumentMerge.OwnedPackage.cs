using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

/// <summary>The package side of a merge when both documents are held by OfficeIMO's own package.</summary>
internal sealed partial class WordDocumentMerge {

    private OfficeOpcEditablePackage SourcePackage => _sourceView.Package.OwnedPackage;
    private OfficeOpcEditablePackage DestinationPackage => _destinationView.Package.OwnedPackage;

    private WordPackagePartCopier PartCopier => _partCopier ??= new WordPackagePartCopier(SourcePackage, DestinationPackage,
        (target, contentType) => {
            if (contentType == WordPackageView.HeaderContentType || contentType == WordPackageView.FooterContentType) _ownedImportedStories.Add(target);
        });

    private readonly Dictionary<string, Dictionary<string, WordPackagePartCopier.Link>> _sourceLinks = new(StringComparer.Ordinal);
    private readonly Dictionary<(string Owner, string Copy), string> _copyRelationships = new();

    private string OwnedEnsureRelationship(string relationshipId, string sourcePart, string destinationPart) {
        if (!_sourceLinks.TryGetValue(sourcePart, out Dictionary<string, WordPackagePartCopier.Link>? links)) {
            _sourceLinks.Add(sourcePart, links = new Dictionary<string, WordPackagePartCopier.Link>(StringComparer.Ordinal));
            foreach (WordPackagePartCopier.Link link in WordPackagePartCopier.Links(SourcePackage, sourcePart)) {
                if (!links.ContainsKey(link.Id)) links.Add(link.Id, link);
            }
        }
        if (!links.TryGetValue(relationshipId, out WordPackagePartCopier.Link source)) return relationshipId;

        OfficeOpcEditablePackage destination = DestinationPackage;
        if (source.Part is { } part) {
            // Only this merge knows its copies, so it alone relates parts of the destination to them.
            (string, string) use = (destinationPart, PartCopier.Copy(part));
            if (!_copyRelationships.TryGetValue(use, out string? id)) {
                PartCopier.CopyDiagramDrawing(source.Type, use.Item2, sourcePart, destinationPart, links);
                id = destination.AddRelationship(destinationPart, source.Type, WordPackagePartCopier.RelationshipTarget(destinationPart, use.Item2),
                    id: OfficeOpcEditablePackage.RandomRelationshipId());
                _copyRelationships.Add(use, id);
            }
            return id;
        }
        if (source.External || source.Type == WordPackageView.HyperlinkRelationshipType) {
            return destination.AddRelationship(destinationPart, source.Type, source.Target, external: source.External, id: OfficeOpcEditablePackage.RandomRelationshipId());
        }
        return relationshipId;
    }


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
            case WordPackageView.CommentsExtendedRelationshipType:
                WordComment.GetCommentRoot(_destination, extended: true, create: true);
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(relationship));
        }
        return WordPackageView.For(_destination).Main!.FirstPart(relationship)
            ?? throw new InvalidOperationException("The destination story part could not be created.");
    }

    /// <summary>Gives the first imported section its own empty header or footer where the destination has one it would inherit.</summary>
    private void OwnedPreventDestinationHeaderFooterInheritance(DestinationIdentifiers destinationStories, OfficeXmlNode firstSourceSection) {
        foreach (string type in new[] { "default", "even", "first" }) {
            Ensure("headerReference", "header", "hdr", WordPackageView.HeaderContentType);
            Ensure("footerReference", "footer", "ftr", WordPackageView.FooterContentType);

            void Ensure(string referenceName, string name, string rootName, string contentType) {
                if (!destinationStories.HasHeaderReference(referenceName, type) ||
                    HasChildReference(firstSourceSection, referenceName, type)) return;
                OfficeOpcEditablePackage package = DestinationPackage;
                string part = WordPackagePartCopier.FreePartName(package, "/word/" + name + "1.xml");
                OfficeXmlTree tree = package.CreateXmlPart(part, contentType, W, rootName);
                tree.Append(tree.Root, tree.CreateElement(W, "p"));
                string mainPart = _destinationView.PartName;
                string id = package.AddRelationship(mainPart, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + name,
                    WordPackagePartCopier.RelationshipTarget(mainPart, part), id: OfficeOpcEditablePackage.RandomRelationshipId());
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

    }

    private void OwnedMergeImportedNamespaces() {
        // A fresh view: the import can have created story parts after the merge's own view read its relationships.
        WordPartView destinationView = WordPackageView.For(_destination).Main!;
        MergeOwnedNamespaces(_sourceView.Root, destinationView.Root);
        foreach (string relationship in new[] {
                     WordPackageView.StylesRelationshipType, WordPackageView.NumberingRelationshipType, WordPackageView.FootnotesRelationshipType,
                     WordPackageView.EndnotesRelationshipType, WordPackageView.CommentsRelationshipType, WordPackageView.CommentsExtendedRelationshipType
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
    internal static void MergeOwnedNamespaces(OfficeXmlNode source, OfficeXmlNode destination) {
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
