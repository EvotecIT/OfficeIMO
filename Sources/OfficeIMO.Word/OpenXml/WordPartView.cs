using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// A relationship of a part as Word reads it: an internal one names its target part, while an external or hyperlink
/// relationship keeps its target as written.
/// </summary>
internal readonly struct WordPartRelationship {
    private readonly OfficeOpcRelationship? _relationship;

    internal WordPartRelationship(OfficeOpcRelationship relationship) => _relationship = relationship;

    internal string Id => _relationship?.Id!;
    internal string Type => _relationship?.Type!;
    internal bool IsExternal => _relationship?.IsExternal == true;

    internal string? Target => _relationship == null ? null
        : IsExternal || string.Equals(_relationship.Type, WordPackageView.HyperlinkRelationshipType, StringComparison.Ordinal)
            ? _relationship.Target
            : _relationship.TargetPartName;
}

/// <summary>
/// The parts of a Word package as readers that walk its markup see them, over the document's own package. Each part is
/// read through <see cref="WordPartView"/>, which hands out its elements as <see cref="OfficeXmlNode"/>.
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
    internal const string ThemeRelationshipType = OfficeOpcRelationshipTypes.Theme;
    internal const string CommentsRelationshipType = OfficeOpcRelationshipTypes.Comments;
    internal const string CommentsIdsRelationshipType = "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds";
    internal const string PeopleRelationshipType = "http://schemas.microsoft.com/office/2011/relationships/people";
    internal const string CommentsExtendedRelationshipType = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";
    internal const string CommentsExtensibleRelationshipType = "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible";
    internal const string ImageRelationshipType = OfficeOpcRelationshipTypes.Image;
    internal const string HyperlinkRelationshipType = OfficeOpcRelationshipTypes.Hyperlink;
    internal const string CustomXmlRelationshipType = OfficeOpcRelationshipTypes.CustomXml;
    internal const string CustomXmlPropertiesRelationshipType = OfficeOpcRelationshipTypes.CustomXmlProperties;
    internal const string AlternativeFormatRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "aFChunk";
    internal const string WebSettingsRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "webSettings";
    private const string WordprocessingMlContentTypePrefix = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    internal const string HeaderContentType = WordprocessingMlContentTypePrefix + "header+xml";
    internal const string FooterContentType = WordprocessingMlContentTypePrefix + "footer+xml";
    internal const string NumberingContentType = WordprocessingMlContentTypePrefix + "numbering+xml";
    internal const string StylesContentType = WordprocessingMlContentTypePrefix + "styles+xml";

    /// <summary>The content type of a WordprocessingML part, such as <c>footnotes</c> or <c>styles</c>.</summary>
    internal static string WordprocessingMlContentType(string partKind) => WordprocessingMlContentTypePrefix + partKind + "+xml";

    private readonly OfficeOpcEditablePackage? _owned;
    private readonly string? _ownedMainName;
    private readonly Dictionary<string, WordPartView> _ownedParts = new(OfficeAsciiIgnoreCaseComparer.Instance);
    private WordPartView? _main;
    private bool _mainRead;

    private WordPackageView(WordDocument? document, WordPackageModel owned) {
        Document = document;
        Model = owned;
        _owned = owned.Package;
        _ownedMainName = owned.MainPartName;
    }

    /// <summary>The package model the view reads, or null for a package read on its own.</summary>
    private WordPackageModel? Model { get; }

    /// <summary>The document the package belongs to, or null for a package read on its own.</summary>
    internal WordDocument? Document { get; }

    internal static void CopyGridNormalizationState(OfficeXmlNode source, OfficeXmlNode copy) =>
        WordTable.CopyGridNormalizationState(source, copy);

    /// <summary>
    /// The package of <paramref name="document"/>, or the copy a disposed document keeps for its paragraphs. The view is
    /// kept with the document while it reads the same package model. Its part views check the package on every read,
    /// so they follow edits to part markup and relationships.
    /// </summary>
    internal static WordPackageView For(WordDocument document) {
        WordPackageModel model = document._ownedModel ?? (document.IsDisposed ? document.DisposedReadModel : null)
            ?? throw new ObjectDisposedException(nameof(WordDocument));
        WordPackageView? view = Volatile.Read(ref document._packageView);
        if (view != null && ReferenceEquals(view.Model, model)) return view;
        view = new WordPackageView(document, model);
        Volatile.Write(ref document._packageView, view);
        return view;
    }

    /// <summary>Looks up the owning story by its root element, without changing how the package is held.</summary>
    internal static WordPartView? PartContaining(WordDocument document, OfficeXmlNode paragraph) {
        if (DetachedOwnerOf(paragraph) is { } detachedOwner) return detachedOwner;
        WordPackageView package = For(document);
        WordPartView? main = package.Main;
        if (main == null) return null;
        OfficeXmlNode root = paragraph;
        while (!root.Parent.IsNone) root = root.Parent;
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
    /// The owned package that parsed <paramref name="element"/>'s part, and that part's view; null for an element of a
    /// detached tree. The view reads relationships and related parts without the document that holds the package.
    /// </summary>
    internal static WordPartView? OwnedPartContaining(OfficeXmlNode element) {
        if (DetachedOwnerOf(element) is { } detachedOwner) return detachedOwner;
        if (element.Tree is { } projection && ProjectionOwners.TryGetValue(projection, out List<(OfficeXmlNode Root, WordPartView Part)>? owners)) {
            for (OfficeXmlNode current = element; current.Exists; current = current.Parent) {
                foreach ((OfficeXmlNode root, WordPartView part) in owners) if (current == root) return part;
            }
        }
        if (element.Tree is not { Package: { } package } tree) return null;
        string? partName = package.FindPartName(tree);
        return partName == null ? null : new WordPackageView(package).OwnedPart(partName);
    }

    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<OfficeXmlTree, List<(OfficeXmlNode Root, WordPartView Part)>> ProjectionOwners = new();

    /// <summary>
    /// Lets an element of a tree that was made from a part, and all that is in it, resolve relationships against that part for
    /// as long as the tree is in use. The nearest element with a part of its own decides.
    /// </summary>
    internal static void SetProjectionOwner(OfficeXmlNode root, WordPartView part) {
        // The document takes a tree for its own by the package.
        root.Tree!.Package ??= part.Package.OwnedPackage;
        ProjectionOwners.GetOrCreateValue(root.Tree).Add((root, part));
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

    /// <summary>The main document part, or null when the package has none.</summary>
    internal WordPartView? Main {
        get {
            if (Volatile.Read(ref _mainRead)) return _main;
            // The view is shared by concurrent readers, so the flag is set only once the part is assigned.
            lock (_ownedParts) {
                if (!_mainRead) {
                    if (_ownedMainName != null) _main = OwnedPart(_ownedMainName);
                    Volatile.Write(ref _mainRead, true);
                }
                return _main;
            }
        }
    }

    /// <summary>
    /// The view of a part of OfficeIMO's own package. Two spellings of one part name, such as <c>header1.xml</c> and
    /// <c>%68eader1.xml</c>, share one view, as they share one part; the view keeps the spelling it was first asked for.
    /// </summary>
    internal WordPartView OwnedPart(string partName) {
        string identity = partName.IndexOf('%') < 0 ? partName : OfficeOpcPackage.GetPartIdentity(partName);
        // A document keeps one view, and concurrent readers of the document share it.
        lock (_ownedParts) {
            if (!_ownedParts.TryGetValue(identity, out WordPartView? part)) {
                part = new WordPartView(this, partName);
                _ownedParts.Add(identity, part);
            }
            return part;
        }
    }

    /// <summary>Walks unique, reachable OPC parts, including package-level parts and shared descendants.</summary>
    internal IEnumerable<WordPartView> EnumerateParts(int maximum) {
        IEnumerable<WordPartView> rootParts = WordPartView.ReadOwnedRelationships(OwnedPackage, null)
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
            if (visited.Count > maximum) throw new OfficeLimitExceededException(OfficeLimitOwners.Word, "MaxPackageParts", maximum, message: "The OPC package contains more than " + maximum + " parts.");
            yield return part;
            foreach (WordPartView child in part.ChildParts()) pending.Push(child);
        }
    }

    internal OfficeOpcEditablePackage OwnedPackage => _owned!;

    /// <summary>The text of a relationship target URI as the package API presents it.</summary>
    internal static string UriText(string target) =>
        Uri.TryCreate(target, UriKind.RelativeOrAbsolute, out Uri? uri) ? uri.ToString() : target;
}

/// <summary>One part of a <see cref="WordPackageView"/>: its root element, relationships and content.</summary>
internal sealed partial class WordPartView {
    private OfficeXmlTree? _rootTree;
    private RelationshipSnapshot? _relationshipSnapshot;
    private string? _relationshipsPartName;

    internal WordPartView(WordPackageView package, string partName) {
        Package = package;
        PartName = partName;
    }

    /// <summary>The relationships as read from one version of the part's relationships tree.</summary>
    private sealed class RelationshipSnapshot {
        internal RelationshipSnapshot(OfficeXmlTree? tree, List<WordPartRelationship> relationships) {
            Tree = tree;
            Version = tree?.Version ?? 0;
            Relationships = relationships;
        }
        internal OfficeXmlTree? Tree { get; }
        internal int Version { get; }
        internal List<WordPartRelationship> Relationships { get; }
        internal Dictionary<string, int>? Indexes { get; set; }
    }

    internal WordPackageView Package { get; }

    /// <summary>The part name, such as <c>/word/document.xml</c>, as the part's URI reads.</summary>
    internal string PartName { get; }

    internal string? ContentType => Package.OwnedPackage.GetContentType(PartName);

    /// <summary>The root element of the part, or <see cref="OfficeXmlNode.None"/> for a part without markup.</summary>
    internal OfficeXmlNode Root {
        get {
            // The package hands out the part's current tree, so replaced markup is seen. A part removed after it was
            // read keeps the root it had.
            OfficeOpcEditablePackage package = Package.OwnedPackage;
            OfficeXmlTree? tree = package.GetParsedXml(PartName)
                ?? (_rootTree != null && !package.PartExists(PartName) ? _rootTree : package.GetXml(PartName));
            _rootTree = tree;
            return tree.Root == OfficeXmlTree.NoNode ? default : new OfficeXmlNode(tree, tree.Root);
        }
    }

    internal OfficeXmlNode RootIfLoaded {
        get {
            OfficeXmlTree? tree = Package.OwnedPackage.GetParsedXml(PartName);
            return tree == null ? default : new OfficeXmlNode(tree, tree.Root);
        }
    }

    /// <summary>What the part's content is held as now, with its tree version; see <see cref="WordPartCache{T}"/>.</summary>
    internal object? ContentState(out int version) => Package.OwnedPackage.GetPartContentState(PartName, out version);

    /// <summary>The root element when it has this name, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal OfficeXmlNode RootNamed(int namespaceId, string localName) {
        OfficeXmlNode root = Root;
        return root.Is(namespaceId, localName) ? root : default;
    }

    /// <summary>Every relationship of the part, in the order its relationships part lists them.</summary>
    internal IReadOnlyList<WordPartRelationship> Relationships => CurrentRelationships().Relationships;

    /// <summary>
    /// The relationships as the part's relationships tree now lists them. They are read again only when that tree was
    /// added, replaced, removed or edited since the last read.
    /// </summary>
    private RelationshipSnapshot CurrentRelationships() {
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string relationshipsPart = _relationshipsPartName ??= OfficeOpcPartNames.GetRelationshipsPartName(PartName);
        OfficeXmlTree? tree = package.GetParsedXml(relationshipsPart);
        RelationshipSnapshot? snapshot = Volatile.Read(ref _relationshipSnapshot);
        if (snapshot != null && ReferenceEquals(snapshot.Tree, tree) &&
            (tree != null ? tree.Version == snapshot.Version : !package.PartExists(relationshipsPart))) return snapshot;
        List<WordPartRelationship> relationships = ReadRelationships();
        snapshot = new RelationshipSnapshot(package.GetParsedXml(relationshipsPart), relationships);
        Volatile.Write(ref _relationshipSnapshot, snapshot);
        return snapshot;
    }

    private List<WordPartRelationship> ReadRelationships() => ReadOwnedRelationships(Package.OwnedPackage, PartName);

    internal static List<WordPartRelationship> ReadOwnedRelationships(OfficeOpcEditablePackage package, string? partName) {
        List<OfficeOpcRelationship> read = package.ReadRelationships(partName);
        var relationships = new List<WordPartRelationship>(read.Count);
        foreach (OfficeOpcRelationship relationship in read) relationships.Add(new WordPartRelationship(relationship));
        return relationships;
    }

    private bool TryFindRelationship(string id, out WordPartRelationship relationship) {
        RelationshipSnapshot snapshot = CurrentRelationships();
        List<WordPartRelationship> relationships = snapshot.Relationships;
        Dictionary<string, int>? indexes = snapshot.Indexes;
        if (indexes == null) {
            // The first relationship with an id is the one a lookup finds.
            indexes = new Dictionary<string, int>(relationships.Count, StringComparer.Ordinal);
            for (int index = 0; index < relationships.Count; index++) {
                if (!indexes.ContainsKey(relationships[index].Id)) indexes.Add(relationships[index].Id, index);
            }
            snapshot.Indexes = indexes;
        }
        if (indexes.TryGetValue(id, out int found)) {
            relationship = relationships[found];
            return true;
        }
        relationship = default;
        return false;
    }

    internal static bool IsDataPartReference(string type) => type is
        OfficeOpcRelationshipTypes.Audio or OfficeOpcRelationshipTypes.Video or OfficeOpcRelationshipTypes.Media;

    private bool IsPartRelationship(WordPartRelationship relationship) =>
        !relationship.IsExternal && relationship.Target != null
        && !string.Equals(relationship.Type, WordPackageView.HyperlinkRelationshipType, StringComparison.Ordinal)
        && !IsDataPartReference(relationship.Type)
        && Package.OwnedPackage.PartExists(relationship.Target);

    private WordPartView PartOf(WordPartRelationship relationship) =>
        Package.OwnedPart(relationship.Target!);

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
        return WordPackageView.UriText(relationship.Target ?? string.Empty);
    }

    internal string? HyperlinkTarget(string? id) => HyperlinkTarget(id, out _);

    /// <summary>Reads the hyperlink URI with the original relationship target spelling.</summary>
    internal Uri? HyperlinkUri(string? id, out bool isExternal) {
        isExternal = false;
        if (!TryGetHyperlink(id, out WordPartRelationship relationship)) return null;
        isExternal = relationship.IsExternal;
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
    internal byte[] ReadBytes() => Package.OwnedPackage.ReadPartBytes(PartName);

    /// <summary>The part's content as a read-only stream. The caller disposes it.</summary>
    internal Stream OpenRead() => Package.OwnedPackage.OpenPartRead(PartName);

    internal void ReplaceContent(byte[] content) {
        Package.OwnedPackage.ReplacePart(PartName, content, content.Length);
        Package.Document?._ownedModel?.MarkChanged();
        _rootTree = null;
    }

    internal string AddBibliographyPart(byte[] content) {
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        const string contentType = "application/xml";
        string partName = package.FreePartName("/customXml/item", ".xml");
        using OfficeOpcEditablePackage.Edit edit = package.BeginEdit();
        package.CreateBinaryPart(partName, package.GetContentType(partName) == contentType ? null : contentType, content);
        string relationshipId = package.AddRelationship(PartName, WordPackageView.CustomXmlRelationshipType, partName,
            id: OfficeOpcEditablePackage.RandomRelationshipId());
        edit.Commit();
        Package.Document?._ownedModel?.MarkChanged();
        Added(relationshipId);
        return partName;
    }

    internal WordPartView AddCustomXmlPart(byte[] content, byte[] properties) {
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string partName = Allocate("item");
        string propsName = Allocate("itemProps");
        using OfficeOpcEditablePackage.Edit edit = package.BeginEdit();
        const string contentType = "application/xml";
        package.CreateBinaryPart(partName, package.GetContentType(partName) == contentType ? null : contentType, content);
        package.CreateBinaryPart(propsName, OfficeOpcContentTypes.CustomXmlProperties, properties);
        string id = package.AddRelationship(PartName, WordPackageView.CustomXmlRelationshipType, partName,
            id: OfficeOpcEditablePackage.RandomRelationshipId());
        package.AddRelationship(partName, WordPackageView.CustomXmlPropertiesRelationshipType, propsName,
            id: OfficeOpcEditablePackage.RandomRelationshipId());
        edit.Commit();
        Package.Document?._ownedModel?.MarkChanged();
        Added(id);
        return Package.OwnedPart(partName);

        string Allocate(string basename) {
            string prefix = "/customXml/" + basename;
            // A numbered first part counts as the unnumbered name, so the next one is number 2.
            return package.PartExists(prefix + "1.xml") ? package.NumberedPartName(prefix, ".xml", 2) : package.FreePartName(prefix, ".xml");
        }
    }

    internal string AddAlternativeFormatPart(WordAlternativeFormatImportPartType type, byte[] content) {
        (string extension, string contentType) = type switch {
            WordAlternativeFormatImportPartType.Html => ("htm", "text/html"),
            WordAlternativeFormatImportPartType.Rtf => ("rtf", "application/rtf"),
            WordAlternativeFormatImportPartType.TextPlain => ("txt", "text/plain"),
            _ => throw new InvalidOperationException("Unsupported format type")
        };
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string prefix = PartName.Substring(0, PartName.LastIndexOf('/') + 1) + "afchunk";
        string target = package.FreePartName(prefix, "." + extension);

        using OfficeOpcEditablePackage.Edit edit = package.BeginEdit();
        package.AddDefaultContentType(extension, contentType);
        package.CreateBinaryPart(target, package.GetContentType(target) == contentType ? null : contentType, content);
        string id = package.AddRelationship(PartName, WordPackageView.AlternativeFormatRelationshipType, target,
            id: OfficeOpcEditablePackage.RandomRelationshipId());
        edit.Commit();
        Package.Document?._ownedModel?.MarkChanged();
        return Added(id);
    }

    internal WordPartView AddNotesPart(string name, string relationship) {
        using Stream template = WordEmbeddedMarkup.OpenDefaultPart(name + ".xml");
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string prefix = PartName.Substring(0, PartName.LastIndexOf('/') + 1) + name;
        string target = package.FreePartName(prefix, ".xml");

        using OfficeOpcEditablePackage.Edit edit = package.BeginEdit();
        string contentType = WordPackageView.WordprocessingMlContentType(name);
        package.CreateBinaryPart(target, contentType, OfficeStreamReader.ReadRemainingBytes(template));
        string id = package.AddRelationship(PartName, relationship, target,
            id: OfficeOpcEditablePackage.RandomRelationshipId());
        edit.Commit();
        Package.Document?._ownedModel?.MarkChanged();
        Added(id);
        return Package.OwnedPart(target);
    }

    internal void DiscardAlternativeFormatPart(string id) {
        RemoveOwnedInlineAssetRelationships(new HashSet<string>(StringComparer.Ordinal) { id });
    }

    internal void DiscardHyperlinkRelationships(HashSet<string> ids) {
        RemoveOwnedInlineAssetRelationships(ids);
    }

    internal string AddImagePart(string contentType, Stream content) {
        ThrowIfReadOnly();
        using var bytes = new MemoryStream();
        content.CopyTo(bytes);
        return AddImagePart(contentType, bytes.ToArray());
    }

    /// <summary>Adds an image part that keeps <paramref name="content"/> and returns its relationship id.</summary>
    internal string AddImagePart(string contentType, byte[] content) {
        ThrowIfReadOnly();
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string partName = CreateOwnedImagePart(package, contentType, content);
        Package.Document?._ownedModel?.MarkChanged();
        return Added(package.AddRelationship(PartName, WordPackageView.ImageRelationshipType, partName));
    }

    /// <summary>Adds an embedded package holding <paramref name="content"/> and returns its relationship id.</summary>
    internal string AddEmbeddedPackagePart(string contentType, byte[] content) {
        ThrowIfReadOnly();
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string prefix = PartName.Substring(0, PartName.LastIndexOf('/') + 1) + "embeddings/package";
        string target = package.FreePartName(prefix, ".bin");

        using OfficeOpcEditablePackage.Edit edit = package.BeginEdit();
        package.CreateBinaryPart(target, contentType, content);
        string id = package.AddRelationship(PartName, OfficeOpcRelationshipTypes.Package, target,
            id: OfficeOpcEditablePackage.RandomRelationshipId());
        edit.Commit();
        Package.Document?._ownedModel?.MarkChanged();
        return Added(id);
    }

    // A read-only package rejects new parts before anything is added.
    private void ThrowIfReadOnly() {
        if (Package.Document?.IsOwnedReadOnly == true) throw new IOException("Cannot modify readonly container");
    }

    internal static string CreateOwnedImagePart(OfficeOpcEditablePackage package, string contentType, byte[] bytes) {
        string extension = OfficeIMO.OfficeImageInfo.GetDefaultExtension(OfficeIMO.OfficeImageInfo.FromContentType(contentType));
        string partName = package.FreePartName("/media/image", extension);
        package.AddDefaultContentType(extension.Substring(1), contentType);
        package.CreateBinaryPart(partName, package.GetContentType(partName) == contentType ? null : contentType, bytes);
        return partName;
    }

    internal string AddExternalRelationship(string type, string uri) => Added(
        Package.OwnedPackage.AddRelationship(PartName, type, uri, external: true,
            id: OfficeOpcEditablePackage.RandomRelationshipId()));

    internal string AddHyperlinkRelationship(string uri, bool isExternal) {
        string id = Package.OwnedPackage.AddRelationship(PartName, WordPackageView.HyperlinkRelationshipType, uri, isExternal,
            id: OfficeOpcEditablePackage.RandomRelationshipId());
        Package.Document?._ownedModel?.MarkChanged();
        return Added(id);
    }

    /// <summary>Adds a relationship of <paramref name="type"/> to another part of this package, with a fresh id.</summary>
    internal string AddPartRelationship(string type, string partName) {
        string id = Package.OwnedPackage.AddRelationship(PartName, type, WordPackagePartCopier.RelationshipTarget(PartName, partName),
            id: OfficeOpcEditablePackage.RandomRelationshipId());
        Package.Document?._ownedModel?.MarkChanged();
        return Added(id);
    }

    // The relationships read so far no longer list everything the part holds.
    private string Added(string id) {
        _relationshipSnapshot = null;
        return id;
    }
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
