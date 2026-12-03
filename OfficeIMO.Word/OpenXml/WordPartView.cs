using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

/// <summary>A relationship of a part: an internal one names its target part, an external one its URI as written.</summary>
internal readonly struct WordPartRelationship {
    internal WordPartRelationship(string id, string type, string? target, bool isExternal, Uri? targetUri = null) {
        Id = id;
        Type = type;
        Target = target;
        IsExternal = isExternal;
        TargetUri = targetUri;
    }

    internal string Id { get; }
    internal string Type { get; }
    internal string? Target { get; }
    internal Uri? TargetUri { get; }
    internal bool IsExternal { get; }
}

/// <summary>
/// The parts of a Word package as readers that walk its markup see them, over whatever holds the package: OfficeIMO's
/// own package while the document works without the Open XML SDK, or the SDK package once it is open. Each part is
/// read through <see cref="WordPartView"/>, which hands out its elements as <see cref="OfficeXmlNode"/>. Reading never
/// opens the SDK package.
/// </summary>
internal sealed partial class WordPackageView {
    internal const string HeaderRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "header";
    internal const string FooterRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "footer";
    internal const string FootnotesRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "footnotes";
    internal const string EndnotesRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "endnotes";
    internal const string NumberingRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "numbering";
    internal const string StylesRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "styles";
    internal const string StylesWithEffectsRelationshipType = "http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects";
    internal const string SettingsRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "settings";
    internal const string FontTableRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "fontTable";
    internal const string ThemeRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "theme";
    internal const string CommentsRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments";
    internal const string CommentsIdsRelationshipType = "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds";
    internal const string PeopleRelationshipType = "http://schemas.microsoft.com/office/2011/relationships/people";
    internal const string ImageRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image";
    internal const string HyperlinkRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "hyperlink";
    internal const string CustomXmlRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "customXml";
    internal const string CustomXmlPropertiesRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "customXmlProps";
    internal const string AlternativeFormatRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "aFChunk";

    private readonly OfficeOpcEditablePackage? _owned;
    private readonly string? _ownedMainName;
    private readonly Dictionary<string, WordPartView> _ownedParts = new(OfficeAsciiIgnoreCaseComparer.Instance);
    private readonly Dictionary<object, WordPartView> _sdkParts = new(OfficeIMO.Internal.OfficeReferenceEqualityComparer<object>.Instance);
    private WordPartView? _main;
    private bool _mainRead;

    private WordPackageView(WordDocument? document, WordPackageModel? owned, object? sdkDocument) {
        Document = document;
        _owned = owned?.Package;
        _ownedMainName = owned?.MainPartName;
        SdkDocument = sdkDocument;
    }

    /// <summary>The document the package belongs to, or null for an SDK package read on its own.</summary>
    internal WordDocument? Document { get; }

    /// <summary>The SDK package, or null while the document works on OfficeIMO's own package.</summary>
    internal object? SdkDocument { get; }

    internal bool IsSdk => SdkDocument != null;

    internal static void CopyGridNormalizationState(OfficeXmlNode source, OfficeXmlNode copy) =>
        WordTable.CopyGridNormalizationState(source, copy);

    /// <summary>
    /// The package of <paramref name="document"/> as it is held now. A document that opens the SDK package later needs a
    /// new view; elements read through this one belong to the package it was made over.
    /// </summary>
    internal static WordPackageView For(WordDocument document) {
        WordPackageModel? model = document._ownedModel ?? (document.IsDisposed ? document.DisposedReadModel : null);
        if (model != null) return new WordPackageView(document, model, null);
        return new WordPackageView(document, null, SdkPackageOf(document));
    }

    /// <summary>Looks up the owning story by its root element, without changing how the package is held.</summary>
    internal static WordPartView? PartContaining(WordDocument document, OfficeXmlNode paragraph) {
        if (DetachedOwnerOf(paragraph) is { } detachedOwner) return detachedOwner;
        WordPackageView package = For(document);
        WordPartView? main = package.Main;
        if (main == null) return null;
        OfficeXmlNode root = paragraph;
        while (!root.Parent.IsNone) root = root.Parent;
        if (package.IsSdk && root.NamespaceId == WordXml.W && root.LocalName is "p" or "tbl")
            return package.SdkPart(WordPartOwnership.ResolveOwner(document, root));
        string? relationshipType = root.NamespaceId == WordXml.W ? root.LocalName switch {
            "hdr" => HeaderRelationshipType,
            "ftr" => FooterRelationshipType,
            "footnotes" => FootnotesRelationshipType,
            "endnotes" => EndnotesRelationshipType,
            "comments" => CommentsRelationshipType,
            _ => null
        } : null;
        return relationshipType == null ? main : main.Parts(relationshipType).FirstOrDefault(part => part.Root == root);
    }

    /// <summary>
    /// The owned package that parsed <paramref name="element"/>'s part, and that part's view; null for an SDK element or a
    /// detached tree. The view reads relationships and related parts without the document that holds the package.
    /// </summary>
    internal static WordPartView? OwnedPartContaining(OfficeXmlNode element) {
        if (DetachedOwnerOf(element) is { } detachedOwner) return detachedOwner;
        if (element.Tree is not { Package: { } package } tree) return null;
        string? partName = package.FindPartName(tree);
        return partName == null ? null : new WordPackageView(package).OwnedPart(partName);
    }

    private static readonly System.Threading.AsyncLocal<DetachedOwner?> ActiveDetachedOwner = new();

    private sealed class DetachedOwner {
        internal DetachedOwner(OfficeXmlNode root, WordPartView part, DetachedOwner? previous) {
            Root = root;
            Part = part;
            Previous = previous;
        }
        internal OfficeXmlNode Root { get; }
        internal WordPartView Part { get; }
        internal DetachedOwner? Previous { get; }
    }

    private sealed class DetachedOwnerScope : IDisposable {
        private readonly DetachedOwner? _previous;
        internal DetachedOwnerScope(DetachedOwner? previous) => _previous = previous;
        public void Dispose() => ActiveDetachedOwner.Value = _previous;
    }

    /// <summary>
    /// Lets a detached copy of owned story content, such as a projected frame, resolve its relationships against the
    /// part the content was copied from.
    /// </summary>
    internal static IDisposable UseDetachedOwner(OfficeXmlNode root, WordPartView part) {
        DetachedOwner? previous = ActiveDetachedOwner.Value;
        ActiveDetachedOwner.Value = new DetachedOwner(root, part, previous);
        return new DetachedOwnerScope(previous);
    }

    private static WordPartView? DetachedOwnerOf(OfficeXmlNode element) {
        DetachedOwner? owner = ActiveDetachedOwner.Value;
        if (owner == null || element.Tree == null) return null;
        for (; owner != null; owner = owner.Previous) {
            if (!ReferenceEquals(owner.Root.Tree, element.Tree)) continue;
            for (OfficeXmlNode current = element; current.Exists; current = current.Parent) {
                if (current == owner.Root) return owner.Part;
            }
        }
        return null;
    }

    private WordPackageView(OfficeOpcEditablePackage package) {
        _owned = package;
        _ownedMainName = package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType);
    }

    /// <summary>An SDK package read on its own, for engine code that holds only the SDK package.</summary>
    internal static WordPackageView ForSdkPackage(object sdkDocument) => new(null, null, sdkDocument);

    /// <summary>The main document part, or null when the package has none.</summary>
    internal WordPartView? Main {
        get {
            if (!_mainRead) {
                _mainRead = true;
                if (_ownedMainName != null) {
                    _main = OwnedPart(_ownedMainName);
                } else if (SdkDocument != null) {
                    object? part = SdkMainPart(SdkDocument);
                    _main = part == null ? null : SdkPart(part);
                }
            }
            return _main;
        }
    }

    /// <summary>
    /// The view of a part of OfficeIMO's own package. Two spellings of one part name, such as <c>header1.xml</c> and
    /// <c>%68eader1.xml</c>, share one view, as they share one part; the view keeps the spelling it was first asked for.
    /// </summary>
    internal WordPartView OwnedPart(string partName) {
        string identity = partName.IndexOf('%') < 0 ? partName : OfficeOpcPackage.GetPartIdentity(partName);
        if (!_ownedParts.TryGetValue(identity, out WordPartView? part)) {
            part = new WordPartView(this, partName, null);
            _ownedParts.Add(identity, part);
        }
        return part;
    }

    internal WordPartView SdkPart(object sdkPart) {
        if (!_sdkParts.TryGetValue(sdkPart, out WordPartView? part)) {
            part = new WordPartView(this, SdkPartName(sdkPart), sdkPart);
            _sdkParts.Add(sdkPart, part);
        }
        return part;
    }

    /// <summary>Walks unique, reachable OPC parts, including package-level parts and shared descendants.</summary>
    internal IEnumerable<WordPartView> EnumerateParts(int maximum) {
        IEnumerable<WordPartView> rootParts = SdkDocument != null
            ? SdkPackageRootParts(SdkDocument).Select(SdkPart)
            : WordPartView.ReadOwnedRelationships(OwnedPackage, null)
                .Where(relationship => !relationship.IsExternal && relationship.Target != null && OwnedPackage.PartExists(relationship.Target))
                .Select(relationship => OwnedPart(relationship.Target!));
        return EnumerateParts(rootParts, maximum);
    }

    internal static IEnumerable<WordPartView> EnumerateParts(IEnumerable<WordPartView> roots, int maximum) {
        var pending = new Stack<WordPartView>(roots);
        var visited = new HashSet<WordPartView>();
        while (pending.Count > 0) {
            WordPartView part = pending.Pop();
            if (!visited.Add(part)) continue;
            if (visited.Count > maximum) throw new InvalidDataException("The OPC package contains more than " + maximum + " parts.");
            yield return part;
            foreach (WordPartView child in part.ChildParts()) pending.Push(child);
        }
    }

    internal OfficeOpcEditablePackage OwnedPackage => _owned ?? throw new InvalidOperationException("The package is held by the Open XML SDK.");

    /// <summary>The text of a relationship target URI as the package API presents it.</summary>
    internal static string UriText(string target) =>
        Uri.TryCreate(target, UriKind.RelativeOrAbsolute, out Uri? uri) ? uri.ToString() : target;
}

/// <summary>One part of a <see cref="WordPackageView"/>: its root element, relationships and content.</summary>
internal sealed partial class WordPartView {
    private OfficeXmlNode _root;
    private bool _rootRead;
    private List<WordPartRelationship>? _relationships;
    private Dictionary<string, int>? _relationshipIndexes;

    internal WordPartView(WordPackageView package, string partName, object? sdkPart) {
        Package = package;
        PartName = partName;
        SdkPart = sdkPart;
    }

    internal WordPackageView Package { get; }

    /// <summary>The part name, such as <c>/word/document.xml</c>, as the part's URI reads.</summary>
    internal string PartName { get; }

    /// <summary>The SDK part, or null for a part of OfficeIMO's own package.</summary>
    internal object? SdkPart { get; }

    internal string? ContentType => SdkPart != null ? WordPackageView.SdkContentType(SdkPart) : Package.OwnedPackage.GetContentType(PartName);

    /// <summary>The root element of the part, or <see cref="OfficeXmlNode.None"/> for a part without markup.</summary>
    internal OfficeXmlNode Root {
        get {
            if (!_rootRead) {
                _rootRead = true;
                if (SdkPart != null && WordPackageView.SdkIsUnloadedStylesPart(SdkPart)) {
                    // A styles part the SDK hasn't loaded is read from its content, so reading it doesn't load it; it
                    // holds no unsaved edits, and readers never edit it.
                    byte[] content = ReadBytes();
                    OfficeXmlTree tree = OfficeXmlTree.Parse(content, content.Length, new OfficeXmlNamespaces.Table());
                    _root = new OfficeXmlNode(tree, tree.Root);
                } else if (SdkPart != null) {
                    _root = OfficeXmlNode.FromSdk(WordPackageView.SdkRootElement(SdkPart));
                } else {
                    OfficeXmlTree tree = Package.OwnedPackage.GetXml(PartName);
                    _root = tree.Root == OfficeXmlTree.NoNode ? default : new OfficeXmlNode(tree, tree.Root);
                }
            }
            return _root;
        }
    }

    internal OfficeXmlNode RootIfLoaded {
        get {
            if (SdkPart != null) return OfficeXmlNode.FromSdk(WordPackageView.SdkRootElement(SdkPart, onlyIfLoaded: true));
            OfficeXmlTree? tree = Package.OwnedPackage.GetParsedXml(PartName);
            return tree == null ? default : new OfficeXmlNode(tree, tree.Root);
        }
    }

    /// <summary>The root element when it has this name, as a typed SDK part root reads.</summary>
    internal OfficeXmlNode RootNamed(int namespaceId, string localName) {
        OfficeXmlNode root = Root;
        return root.Is(namespaceId, localName) ? root : default;
    }

    /// <summary>Every relationship of the part, in the order its relationships part lists them.</summary>
    internal IReadOnlyList<WordPartRelationship> Relationships => _relationships ??= ReadRelationships();

    private List<WordPartRelationship> ReadRelationships() => SdkPart != null
        ? WordPackageView.SdkRelationships(SdkPart) : ReadOwnedRelationships(Package.OwnedPackage, PartName);

    internal static List<WordPartRelationship> ReadOwnedRelationships(OfficeOpcEditablePackage package, string? partName) {
        var relationships = new List<WordPartRelationship>();
        string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(partName);
        if (!package.PartExists(relationshipsPart)) return relationships;
        OfficeXmlTree tree = package.GetXml(relationshipsPart);
        string? sourceDirectory = OfficeOpcPartNames.GetRelationshipSourceDirectory(relationshipsPart);
        for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
            node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
            string? id = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id");
            string? type = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Type");
            string? target = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target");
            if (id == null || type == null) continue;
            // Strict relationship types read as their transitional spelling, as the shared package reader reads them.
            type = OfficeXmlNamespaces.NormalizeRelationshipType(type);
            bool external = string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
            if (!external && !string.Equals(type, WordPackageView.HyperlinkRelationshipType, StringComparison.Ordinal)) {
                target = OfficeOpcPartNames.ResolveRelationshipTargetFrom(sourceDirectory, target);
            }
            relationships.Add(new WordPartRelationship(id, type, target, external));
        }
        return relationships;
    }

    private bool TryFindRelationship(string id, out WordPartRelationship relationship) {
        IReadOnlyList<WordPartRelationship> relationships = Relationships;
        if (_relationshipIndexes == null) {
            // The first relationship with an id is the one a lookup finds.
            var indexes = new Dictionary<string, int>(relationships.Count, StringComparer.Ordinal);
            for (int index = 0; index < relationships.Count; index++) {
                if (!indexes.ContainsKey(relationships[index].Id)) indexes.Add(relationships[index].Id, index);
            }
            _relationshipIndexes = indexes;
        }
        if (_relationshipIndexes.TryGetValue(id, out int found)) {
            relationship = relationships[found];
            return true;
        }
        relationship = default;
        return false;
    }

    internal static bool IsDataPartReference(string type) => type is
        OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio" or
        OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "video" or
        "http://schemas.microsoft.com/office/2007/relationships/media";

    private bool IsPartRelationship(WordPartRelationship relationship) =>
        !relationship.IsExternal && relationship.Target != null
        && !string.Equals(relationship.Type, WordPackageView.HyperlinkRelationshipType, StringComparison.Ordinal)
        && !IsDataPartReference(relationship.Type)
        && (SdkPart != null || Package.OwnedPackage.PartExists(relationship.Target));

    private WordPartView PartOf(WordPartRelationship relationship) =>
        SdkPart != null ? Package.SdkPart(WordPackageView.SdkPartById(SdkPart, relationship.Id)!) : Package.OwnedPart(relationship.Target!);

    /// <summary>The part an internal relationship targets, or null for a missing, external or hyperlink relationship.</summary>
    internal WordPartView? GetPartById(string id) =>
        TryFindRelationship(id, out WordPartRelationship relationship) && IsPartRelationship(relationship) ? PartOf(relationship) : null;

    /// <summary>The relationship type of the part <paramref name="id"/> targets, or null.</summary>
    internal string? PartRelationshipType(string id) =>
        TryFindRelationship(id, out WordPartRelationship relationship) && IsPartRelationship(relationship) ? relationship.Type : null;

    /// <summary>The parts of a relationship type, in relationship order.</summary>
    internal IEnumerable<WordPartView> Parts(string relationshipType) {
        foreach (WordPartRelationship relationship in Relationships) {
            if (string.Equals(relationship.Type, relationshipType, StringComparison.Ordinal) && IsPartRelationship(relationship)) {
                yield return PartOf(relationship);
            }
        }
    }

    /// <summary>Every part this part relates to, in relationship order.</summary>
    internal IEnumerable<WordPartView> ChildParts() {
        foreach (WordPartRelationship relationship in Relationships) {
            if (IsPartRelationship(relationship)) yield return PartOf(relationship);
        }
    }

    /// <summary>The first part of a relationship type, or null.</summary>
    internal WordPartView? FirstPart(string relationshipType) {
        foreach (WordPartView part in Parts(relationshipType)) return part;
        return null;
    }

    /// <summary>A hyperlink relationship's target as its URI reads, and whether it is external; null when there is none.</summary>
    internal string? HyperlinkTarget(string? id, out bool isExternal) {
        isExternal = false;
        if (!TryGetHyperlink(id, out WordPartRelationship relationship)) return null;
        isExternal = relationship.IsExternal;
        return relationship.TargetUri?.ToString() ?? WordPackageView.UriText(relationship.Target ?? string.Empty);
    }

    internal string? HyperlinkTarget(string? id) => HyperlinkTarget(id, out _);

    /// <summary>Reads the hyperlink URI with the original relationship target spelling.</summary>
    internal Uri? HyperlinkUri(string? id, out bool isExternal) {
        isExternal = false;
        if (!TryGetHyperlink(id, out WordPartRelationship relationship)) return null;
        isExternal = relationship.IsExternal;
        if (relationship.TargetUri is { } original) return original;
        return Uri.TryCreate(relationship.Target ?? string.Empty, UriKind.RelativeOrAbsolute, out Uri? uri) ? uri : null;
    }

    private bool TryGetHyperlink(string? id, out WordPartRelationship relationship) {
        relationship = default;
        return !string.IsNullOrEmpty(id) && TryFindRelationship(id!, out relationship)
            && string.Equals(relationship.Type, WordPackageView.HyperlinkRelationshipType, StringComparison.Ordinal);
    }

    /// <summary>An external relationship that is not a hyperlink: its type and target URI text; false when there is none.</summary>
    internal bool TryGetExternalRelationship(string id, out string type, out string uri) {
        if (TryFindRelationship(id, out WordPartRelationship relationship) && relationship.IsExternal
            && !string.Equals(relationship.Type, WordPackageView.HyperlinkRelationshipType, StringComparison.Ordinal)
            && !IsDataPartReference(relationship.Type)) {
            type = relationship.Type;
            uri = WordPackageView.UriText(relationship.Target ?? string.Empty);
            return true;
        }
        type = string.Empty;
        uri = string.Empty;
        return false;
    }

    internal bool HasExternalRelationship(string id) => TryGetExternalRelationship(id, out _, out _);

    /// <summary>The target of a relationship exactly as its relationships part writes it, or null when there is none.</summary>
    internal string? RawTarget(string id) => TryFindRelationship(id, out WordPartRelationship relationship) ? relationship.Target : null;

    /// <summary>The part's content.</summary>
    internal byte[] ReadBytes() {
        if (SdkPart == null) return Package.OwnedPackage.ReadPartBytes(PartName);
        using Stream stream = WordPackageView.SdkOpenRead(SdkPart);
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    /// <summary>The part's content as a read-only stream. The caller disposes it.</summary>
    internal Stream OpenRead() => SdkPart != null
        ? WordPackageView.SdkOpenRead(SdkPart)
        : Package.OwnedPackage.OpenPartRead(PartName);

    internal void ReplaceContent(byte[] content) {
        if (SdkPart != null) {
            WordPackageView.SdkReplaceContent(SdkPart, content);
        } else {
            Package.OwnedPackage.ReplacePart(PartName, content, content.Length);
            Package.Document?._ownedModel?.MarkChanged();
        }
        _root = default;
        _rootRead = false;
    }

    internal string AddBibliographyPart(byte[] content) {
        if (SdkPart != null) return WordPackageView.SdkAddBibliographyPart(SdkPart, content);
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        const string contentType = "application/xml";
        string partName = "/customXml/item.xml";
        for (int index = 2; package.PartExists(partName); index++) {
            partName = "/customXml/item" + index.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".xml";
        }
        using OfficeOpcEditablePackage.Edit edit = package.BeginEdit();
        package.CreateBinaryPart(partName, package.GetContentType(partName) == contentType ? null : contentType, content);
        string relationshipId = package.AddRelationship(PartName, WordPackageView.CustomXmlRelationshipType, partName,
            id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
        edit.Commit();
        Package.Document?._ownedModel?.MarkChanged();
        Added(relationshipId);
        return partName;
    }

    internal WordPartView AddCoverPageDataPart(byte[] content, byte[] properties) {
        if (SdkPart != null) {
            object part = WordPackageView.SdkAddCoverPageDataPart(SdkPart, content, properties);
            _relationships = null;
            _relationshipIndexes = null;
            return Package.SdkPart(part);
        }

        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string partName = Allocate("item");
        string propsName = Allocate("itemProps");
        using OfficeOpcEditablePackage.Edit edit = package.BeginEdit();
        const string contentType = "application/xml";
        package.CreateBinaryPart(partName, package.GetContentType(partName) == contentType ? null : contentType, content);
        package.CreateBinaryPart(propsName, "application/vnd.openxmlformats-officedocument.customXmlProperties+xml", properties);
        string id = package.AddRelationship(PartName, WordPackageView.CustomXmlRelationshipType, partName,
            id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
        package.AddRelationship(partName, WordPackageView.CustomXmlPropertiesRelationshipType, propsName,
            id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
        edit.Commit();
        Package.Document?._ownedModel?.MarkChanged();
        Added(id);
        return Package.OwnedPart(partName);

        string Allocate(string basename) {
            string prefix = "/customXml/" + basename;
            string path = prefix + ".xml";
            if (!package.PartExists(path) && !package.PartExists(prefix + "1.xml")) return path;
            for (int index = 2;; index++) {
                path = prefix + index.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".xml";
                if (!package.PartExists(path)) return path;
            }
        }
    }

    internal string AddAlternativeFormatPart(WordAlternativeFormatImportPartType type, byte[] content) {
        if (SdkPart != null) return Added(WordPackageView.SdkAddAlternativeFormatPart(SdkPart, type, content));
        (string extension, string contentType) = type switch {
            WordAlternativeFormatImportPartType.Html => ("htm", "text/html"),
            WordAlternativeFormatImportPartType.Rtf => ("rtf", "application/rtf"),
            WordAlternativeFormatImportPartType.TextPlain => ("txt", "text/plain"),
            _ => throw new InvalidOperationException("Unsupported format type")
        };
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string prefix = PartName.Substring(0, PartName.LastIndexOf('/') + 1) + "afchunk";
        string target = prefix + "." + extension;
        for (int index = 2; package.PartExists(target); index++) {
            target = prefix + index.ToString(System.Globalization.CultureInfo.InvariantCulture) + "." + extension;
        }

        using OfficeOpcEditablePackage.Edit edit = package.BeginEdit();
        package.AddDefaultContentType(extension, contentType);
        package.CreateBinaryPart(target, package.GetContentType(target) == contentType ? null : contentType, content);
        string id = package.AddRelationship(PartName, WordPackageView.AlternativeFormatRelationshipType, target,
            id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
        edit.Commit();
        Package.Document?._ownedModel?.MarkChanged();
        return Added(id);
    }

    internal WordPartView AddNotesPart(string name, string relationship) {
        using Stream template = WordEmbeddedMarkup.OpenDefaultPart(name + ".xml");
        if (SdkPart != null) {
            object part = WordPackageView.SdkAddNotesPart(SdkPart, name, template);
            _relationships = null;
            _relationshipIndexes = null;
            return Package.SdkPart(part);
        }

        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string prefix = PartName.Substring(0, PartName.LastIndexOf('/') + 1) + name;
        string target = prefix + ".xml";
        for (int index = 2; package.PartExists(target); index++) {
            target = prefix + index.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".xml";
        }

        using OfficeOpcEditablePackage.Edit edit = package.BeginEdit();
        string contentType = "application/vnd.openxmlformats-officedocument.wordprocessingml." + name + "+xml";
        package.CreateBinaryPart(target, contentType, OfficeStreamReader.ReadRemainingBytes(template));
        string id = package.AddRelationship(PartName, relationship, target,
            id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
        edit.Commit();
        Package.Document?._ownedModel?.MarkChanged();
        Added(id);
        return Package.OwnedPart(target);
    }

    internal void DiscardAlternativeFormatPart(string id) {
        if (SdkPart != null) {
            WordPackageView.SdkDeletePart(SdkPart, id);
            Added(id);
        } else {
            RemoveOwnedInlineAssetRelationships(new HashSet<string>(StringComparer.Ordinal) { id });
        }
    }

    internal void DiscardHyperlinkRelationships(HashSet<string> ids) {
        if (SdkPart != null) {
            WordPackageView.SdkDeleteHyperlinks(SdkPart, ids);
            _relationships = null;
            _relationshipIndexes = null;
        } else {
            RemoveOwnedInlineAssetRelationships(ids);
        }
    }

    internal string AddImagePart(string contentType, Stream content) {
        if (SdkPart != null) return Added(WordPackageView.SdkAddImagePart(SdkPart, contentType, content));
        ThrowIfReadOnly();
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        using var bytes = new MemoryStream();
        content.CopyTo(bytes);
        string partName = CreateOwnedImagePart(package, contentType, bytes.ToArray());
        Package.Document?._ownedModel?.MarkChanged();
        return Added(package.AddRelationship(PartName, WordPackageView.ImageRelationshipType, partName));
    }

    internal const string PackageRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "package";

    /// <summary>Adds an embedded package holding <paramref name="content"/> and returns its relationship id.</summary>
    internal string AddEmbeddedPackagePart(string contentType, byte[] content) {
        if (SdkPart != null) return Added(WordPackageView.SdkAddEmbeddedPackagePart(SdkPart, contentType, content));
        ThrowIfReadOnly();
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string prefix = PartName.Substring(0, PartName.LastIndexOf('/') + 1) + "embeddings/package";
        string target = prefix + ".bin";
        for (int index = 2; package.PartExists(target); index++) {
            target = prefix + index.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".bin";
        }

        using OfficeOpcEditablePackage.Edit edit = package.BeginEdit();
        package.CreateBinaryPart(target, contentType, content);
        string id = package.AddRelationship(PartName, PackageRelationshipType, target,
            id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
        edit.Commit();
        Package.Document?._ownedModel?.MarkChanged();
        return Added(id);
    }

    // A read-only package rejects new parts before anything is added, as the SDK package does.
    private void ThrowIfReadOnly() {
        if (Package.Document?.IsOwnedReadOnly == true) throw new IOException("Cannot modify readonly container");
    }

    internal static string CreateOwnedImagePart(OfficeOpcEditablePackage package, string contentType, byte[] bytes) {
        string extension = OfficeIMO.Drawing.OfficeImageInfo.GetDefaultExtension(OfficeIMO.Drawing.OfficeImageInfo.FromMimeType(contentType));
        int index = 1;
        string partName;
        do {
            partName = "/media/image" + (index == 1 ? "" : index.ToString(System.Globalization.CultureInfo.InvariantCulture)) + extension;
            index++;
        } while (package.PartExists(partName));
        package.AddDefaultContentType(extension.Substring(1), contentType);
        package.CreateBinaryPart(partName, package.GetContentType(partName) == contentType ? null : contentType, bytes);
        return partName;
    }

    internal string AddExternalRelationship(string type, string uri) => Added(SdkPart == null
        ? Package.OwnedPackage.AddRelationship(PartName, type, uri, external: true,
            id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16))
        : WordPackageView.SdkAddExternalRelationship(SdkPart, type, uri));

    internal string AddHyperlinkRelationship(string uri, bool isExternal) {
        if (SdkPart != null) return Added(WordPackageView.SdkAddHyperlinkRelationship(SdkPart, uri, isExternal));
        string id = Package.OwnedPackage.AddRelationship(PartName, WordPackageView.HyperlinkRelationshipType, uri, isExternal,
            id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
        Package.Document?._ownedModel?.MarkChanged();
        return Added(id);
    }

    // The relationships read so far no longer list everything the part holds.
    private string Added(string id) {
        _relationships = null;
        _relationshipIndexes = null;
        return id;
    }

    private object RequireSdkPart() => SdkPart ?? throw new InvalidOperationException("Parts are added only to an SDK package.");
}

/// <summary>An attribute of an element: its prefix as written, local name, namespace URI and value.</summary>
internal readonly struct WordXmlAttribute {
    internal WordXmlAttribute(string prefix, string localName, string namespaceUri, string value) {
        Prefix = prefix;
        LocalName = localName;
        NamespaceUri = namespaceUri;
        Value = value;
    }

    internal string Prefix { get; }
    internal string LocalName { get; }
    internal string NamespaceUri { get; }
    internal string Value { get; }
}
