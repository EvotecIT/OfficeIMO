using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// A Word package held by OfficeIMO's own Open XML layer: the loaded bytes, the editable package over them, and the
/// main document part as an element tree, parsed on first use. Parts the engine does not model stay as they were read
/// and are written back untouched.
/// </summary>
internal sealed class WordPackageModel : IDisposable {
    internal const string DocumentMainContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";

    private readonly Stream _source;
    private byte[]? _sourceBytes;
    private byte[]? _encodedSourceBytes;
    private OfficeXmlTree? _document;
    private OfficeXmlTree? _settings;
    private int _body = OfficeXmlTree.NoNode;

    private WordPackageModel(byte[]? sourceBytes, Stream source, OfficeOpcEditablePackage package, string mainPartName) {
        _sourceBytes = sourceBytes;
        _source = source;
        Package = package;
        MainPartName = mainPartName;
    }

    /// <summary>
    /// The bytes the package was loaded from. A package opened over a stream reads them from it on first use, so a
    /// document that never needs the whole package never holds a copy of it.
    /// </summary>
    internal byte[] SourceBytes => _sourceBytes ??= ReadSource(_source);

    /// <summary>The length of the package the model was loaded from, without reading it.</summary>
    internal long SourceLength => _sourceBytes?.LongLength ?? _source.Length;

    /// <summary>A buffer capacity for writing the package again.</summary>
    private int SaveCapacity => (int)Math.Min(int.MaxValue - 4096, SourceLength) + 4096;

    private static byte[] ReadSource(Stream source) {
        long position = source.Position;
        try {
            source.Position = 0;
            return OfficeStreamReader.ReadAllBytes(source, CancellationToken.None);
        } finally {
            source.Position = position;
        }
    }

    /// <summary>The configured limit on characters in one XML part, or zero for none.</summary>
    internal long MaximumCharactersInPart { get; private init; }

    /// <summary>
    /// Rejects an XML part over <see cref="MaximumCharactersInPart"/> among the parts a document reads as it loads or,
    /// with <paramref name="atSave"/>, the ones it rewrites when it saves. The theme is not among them: only its start is
    /// read, where its fonts are.
    /// </summary>
    /// <exception cref="XmlException">A part exceeds the limit.</exception>
    internal void EnsureWithinCharacterLimit(bool atSave) {
        if (MaximumCharactersInPart <= 0) return;
        IEnumerable<string> parts = atSave
            ? PackageRelatedParts(Package, OfficeOpcRelationshipTypes.ExtendedProperties)
                .Concat(MainRelatedParts(Package, MainPartName, RelationshipType("numbering")))
            : new[] { MainPartName }.Concat(PackageRelatedParts(Package, OfficeOpcRelationshipTypes.CustomProperties))
                .Concat(MainRelatedParts(Package, MainPartName, RelationshipType("settings"), RelationshipType("header"),
                    RelationshipType("footer"), RelationshipType("chart")));
        foreach (string part in parts) {
            // A UTF-8 part has no more characters than bytes, so one within the limit in bytes is within it in characters.
            // A part already parsed reports no stored length; its stored markup is still what is checked.
            if (Package.TryGetStoredLength(part, out long length) && length <= MaximumCharactersInPart) continue;
            using Stream? content = Package.OpenStoredPartRead(part);
            if (content == null) continue;
            using XmlReader reader = XmlReader.Create(content, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = MaximumCharactersInPart
            });
            while (reader.Read()) { }
        }
    }

    internal static string RelationshipType(string name) => OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + name;

    internal static IEnumerable<string> PackageRelatedParts(OfficeOpcEditablePackage package, string type) {
        if (package.GetRelatedPartName(null, type) is { } name && package.PartExists(name)) yield return name;
    }

    /// <summary>The internal targets of the main part's relationships of the given types, in relationship order.</summary>
    internal static IEnumerable<string> MainRelatedParts(OfficeOpcEditablePackage package, string mainPartName, params string[] types) {
        if (!package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(mainPartName))) yield break;
        OfficeXmlTree relationships = package.GetRelationships(mainPartName);
        for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship");
             node != OfficeXmlTree.NoNode;
             node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
            string? type = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Type");
            if (type == null || Array.IndexOf(types, OfficeXmlNamespaces.NormalizeRelationshipType(type)) < 0) continue;
            string? id = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Id");
            if (id != null && package.GetRelationshipTarget(mainPartName, id) is { } target && package.PartExists(target)) yield return target;
        }
    }

    /// <summary>
    /// The bytes as they were stored, which signatures cover: the same as <see cref="SourceBytes"/> except for a Strict
    /// document, which loads in its Transitional form.
    /// </summary>
    internal byte[] EncodedSourceBytes => _encodedSourceBytes ?? SourceBytes;

    internal OfficeOpcEditablePackage Package { get; }

    internal string MainPartName { get; }

    internal OfficeXmlNamespaces.Table Namespaces => Package.Namespaces;

    /// <summary>The main document part, parsed on first use.</summary>
    internal OfficeXmlTree Document => _document ??= Package.GetXml(MainPartName);

    /// <summary>Whether the main document part has been parsed.</summary>
    internal bool IsDocumentParsed => _document != null;

    /// <summary>The <c>w:body</c> element of the main document part.</summary>
    internal int Body {
        get {
            if (_body == OfficeXmlTree.NoNode) {
                OfficeXmlTree document = Document;
                _body = document.FindChild(document.Root, OfficeXmlNamespaces.WordprocessingML, "body");
                if (_body == OfficeXmlTree.NoNode) throw new InvalidDataException("The main document part has no body.");
            }
            return _body;
        }
    }

    /// <summary>Whether anything was edited since the package was loaded.</summary>
    internal bool IsChanged => _isChanged || _document?.IsChanged == true || Package.HasChangedXml(_document);
    private bool _isChanged;

    /// <summary>Whether the body has its final section properties for editing; see <see cref="WordOwnedEdits.PrepareBodyEdit"/>.</summary>
    internal bool BodyPrepared { get; set; }

    private WordOwnedStyles? _styles;
    // Unedited styles are shared by packages opened from the same source bytes.
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<byte[], WordOwnedStyles> StylesBySource = new();

    private bool _stylesEdited;
    internal bool StylesEdited => _stylesEdited;

    /// <summary>The style definitions of the package, read on first use.</summary>
    // Styles read with markup-compatibility processing differ from the ones other loads of the same bytes see.
    private bool _sharesSourceStyles;

    internal WordOwnedStyles Styles => _styles ??= _stylesEdited || !_sharesSourceStyles ? WordOwnedStyles.Read(this)
        : StylesBySource.GetValue(SourceBytes, _ => WordOwnedStyles.Read(this));

    internal void InvalidateOwnedStyles() {
        _stylesEdited = true;
        _styles = null;
    }

    /// <summary>Drops the settings or styles read from their part after it was replaced, and the main part's relationship targets.</summary>
    internal void ForgetPartReads(bool settings, bool styles) {
        if (styles) InvalidateOwnedStyles();
        if (settings) _settings = null;
        lock (_relatedPartCandidates) _relatedPartCandidates.Clear();
    }

    private bool? _bodyHasFieldsOrContentControls;

    /// <summary>
    /// Whether the main part holds a content control or a field, either of which may be a table of contents in the body.
    /// Cached until field authoring changes the body.
    /// </summary>
    internal bool BodyHasFieldsOrContentControls => _bodyHasFieldsOrContentControls ??= ContainsFieldOrContentControl(Document);

    internal void NoteBodyFieldAdded() => _bodyHasFieldsOrContentControls = true;

    private static bool ContainsFieldOrContentControl(OfficeXmlTree tree) {
        foreach (int node in ElementsInOrder(tree)) {
            if (tree.NamespaceOf(node) != OfficeXmlNamespaces.WordprocessingML) continue;
            if (tree.LocalNameOf(node) is "sdt" or "fldSimple" or "instrText" or "fldChar") return true;
        }
        return false;
    }

    /// <summary>Whether the package has a settings part.</summary>
    internal bool HasSettings => WordOwnedSave.RelatedParts(this, WordPackageView.SettingsRelationshipType).Any();

    /// <summary>Whether hidden-data removal took out the revision identifiers, so saving must not add new ones.</summary>
    internal bool RevisionIdentifiersRemoved { get; set; }

    /// <summary>Whether the document was created from a default package rather than opened from a file.</summary>
    internal bool IsNewDocument { get; private init; }

    internal bool HasApplicationSignatureMetadata { get; set; }
    internal bool HasPackageSignatureMarkup { get; set; }

    /// <summary>
    /// Whether the content types declare XML signatures without an origin part to hold them, which still makes the
    /// package one that saving may invalidate.
    /// </summary>
    internal bool AdvertisesXmlSignatures { get; set; }
    internal bool HasSignatureMarkup => HasApplicationSignatureMetadata || HasPackageSignatureMarkup || AdvertisesXmlSignatures;

    internal OfficeXmlNode ApplicationPropertiesRoot(bool create) =>
        PackagePropertyRoot(OfficeOpcRelationshipTypes.ExtendedProperties, "/docProps/app.xml",
            OfficeOpcContentTypes.ExtendedProperties,
            OfficeXmlNamespaces.ExtendedProperties, "Properties", create);

    /// <summary>The application (extended) properties part, or null when the package has none.</summary>
    internal string? ApplicationPropertiesPartName =>
        WordOwnedSave.RelatedParts(this, null, new[] { OfficeOpcRelationshipTypes.ExtendedProperties }).FirstOrDefault();

    internal bool HasCustomProperties => WordOwnedSave.RelatedParts(this, null, new[] { OfficeOpcRelationshipTypes.CustomProperties }).Any();

    internal OfficeXmlNode CustomPropertiesRoot(bool create) =>
        PackagePropertyRoot(OfficeOpcRelationshipTypes.CustomProperties, "/docProps/custom.xml",
            OfficeOpcContentTypes.CustomProperties,
            OfficeXmlNamespaces.CustomProperties, "Properties", create);

    private OfficeXmlNode PackagePropertyRoot(string relationshipType, string partName, string contentType,
        int namespaceId, string rootName, bool create) {
        string? existing = WordOwnedSave.RelatedParts(this, null, new[] { relationshipType }).FirstOrDefault();
        if (existing != null) {
            OfficeXmlTree tree = Package.GetXml(existing);
            return tree.IsElement(tree.Root, namespaceId, rootName) ? new OfficeXmlNode(tree, tree.Root) : default;
        }
        if (!create) return default;

        string candidate = Package.FreePartName(partName.Substring(0, partName.Length - ".xml".Length), ".xml");
        OfficeXmlTree created = Package.CreateXmlPart(candidate, contentType, namespaceId, rootName);
        Package.AddRelationship(null, relationshipType, candidate.Substring(1));
        MarkChanged();
        return new OfficeXmlNode(created, created.Root);
    }

    internal OfficeXmlNode SettingsRoot(bool create) {
        _settings ??= RelatedShellPart(WordPackageView.SettingsRelationshipType, "settings", create);
        return RootOf(_settings, "settings");
    }

    internal OfficeXmlNode StylesRoot(bool create) =>
        RootOf(RelatedShellPart(WordPackageView.StylesRelationshipType, "styles", create), "styles");

    internal OfficeXmlNode NumberingRoot(bool create) =>
        RootOf(RelatedShellPart(WordPackageView.NumberingRelationshipType, "numbering", create), "numbering");

    private static OfficeXmlNode RootOf(OfficeXmlTree? tree, string name) =>
        tree != null && tree.IsElement(tree.Root, OfficeXmlNamespaces.WordprocessingML, name)
            ? new OfficeXmlNode(tree, tree.Root)
            : default;

    private OfficeXmlTree? RelatedShellPart(string relationship, string name, bool create) {
        string? part = FirstRelatedPart(relationship);
        if (part != null) return Package.GetXml(part);
        if (!create) return null;
        string partName = Package.FreePartName("/word/" + name, ".xml");
        OfficeXmlTree tree = Package.CreateXmlPart(partName,
            WordPackageView.WordprocessingMlContentType(name),
            OfficeXmlNamespaces.WordprocessingML, name);
        Package.AddRelationship(MainPartName, relationship, OfficeOpcPartNames.GetRelativeTarget(MainPartName, partName));
        MarkChanged();
        return tree;
    }

    private string? _mainRelationshipsPartName;
    private readonly Dictionary<string, RelatedPartCandidates> _relatedPartCandidates = new(StringComparer.Ordinal);

    /// <summary>The targets the main part's relationships of one type name, as read from one version of that tree.</summary>
    private sealed class RelatedPartCandidates {
        internal RelatedPartCandidates(OfficeXmlTree tree, string[] targets) {
            Tree = tree;
            Version = tree.Version;
            Targets = targets;
        }
        internal OfficeXmlTree Tree { get; }
        internal int Version { get; }
        internal string[] Targets { get; }
    }

    /// <summary>
    /// The first part <see cref="WordOwnedSave.RelatedParts(WordPackageModel, string[])"/> lists for one relationship type.
    /// Readers ask for the styles and numbering parts per paragraph, so the targets are read once for each version of the
    /// main part's relationships, and only whether each target exists is checked on every call.
    /// </summary>
    private string? FirstRelatedPart(string relationship) {
        string relationshipsPart = _mainRelationshipsPartName ??= OfficeOpcPartNames.GetRelationshipsPartName(MainPartName);
        // Asking the package for a relationships part it lacks would add an empty one.
        if (!Package.PartExists(relationshipsPart)) return null;
        OfficeXmlTree relationships = Package.GetRelationships(MainPartName);
        RelatedPartCandidates? candidates;
        lock (_relatedPartCandidates) {
            if (!_relatedPartCandidates.TryGetValue(relationship, out candidates) ||
                !ReferenceEquals(candidates.Tree, relationships) || candidates.Version != relationships.Version) {
                candidates = new RelatedPartCandidates(relationships, RelatedPartTargets(relationships, relationship));
                _relatedPartCandidates[relationship] = candidates;
            }
        }
        foreach (string target in candidates.Targets) {
            if (Package.PartExists(target)) return target;
        }
        return null;
    }

    private string[] RelatedPartTargets(OfficeXmlTree relationships, string relationship) {
        List<string>? targets = null;
        for (int child = relationships.FirstChildOf(relationships.Root); child != OfficeXmlTree.NoNode; child = relationships.NextSiblingOf(child)) {
            if (relationships.KindOf(child) != OfficeXmlTreeNodeKind.Element) continue;
            string? type = relationships.GetAttribute(child, OfficeXmlNamespaces.None, "Type");
            if (type == null || !string.Equals(OfficeXmlNamespaces.NormalizeRelationshipType(type), relationship, StringComparison.Ordinal)) continue;
            if (string.Equals(relationships.GetAttribute(child, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.Ordinal)) continue;
            string? id = relationships.GetAttribute(child, OfficeXmlNamespaces.None, "Id");
            string? target = id == null ? null : Package.GetRelationshipTarget(MainPartName, id);
            if (target != null) (targets ??= new List<string>()).Add(target);
        }
        return targets?.ToArray() ?? Array.Empty<string>();
    }

    /// <summary>Whether the settings part has a top-level element named <paramref name="localName"/>.</summary>
    internal bool SettingsHave(string localName) {
        foreach (string part in WordOwnedSave.RelatedParts(this, WordPackageView.SettingsRelationshipType)) {
            OfficeXmlTree settings = Package.GetXml(part);
            if (settings.FindChild(settings.Root, OfficeXmlNamespaces.WordprocessingML, localName) != OfficeXmlTree.NoNode) return true;
        }
        return false;
    }

    /// <summary>Whether paragraph objects were handed out, which may be read after the document is disposed.</summary>
    internal bool ParagraphsHandedOut { get; set; }

    /// <summary>
    /// The position of every element of the main part in document order, indexed by node, or -1 for other nodes. A copy
    /// of the package written from this tree and parsed again holds the same elements in the same order, so paragraphs
    /// find their elements in it through <see cref="ElementsByPosition()"/>.
    /// </summary>
    internal int[] ElementPositions() => ElementPositions(Document);

    internal static int[] ElementPositions(OfficeXmlTree tree) {
        var positions = new int[tree.NodeCount];
        for (int index = 0; index < positions.Length; index++) positions[index] = -1;
        int position = 0;
        foreach (int node in ElementsInOrder(tree)) positions[node] = position++;
        return positions;
    }

    /// <summary>The elements of the main part in document order, the inverse of <see cref="ElementPositions()"/>.</summary>
    internal int[] ElementsByPosition() => ElementsByPosition(Document);

    internal static int[] ElementsByPosition(OfficeXmlTree tree) {
        var nodes = new List<int>(tree.NodeCount);
        foreach (int node in ElementsInOrder(tree)) nodes.Add(node);
        return nodes.ToArray();
    }

    private static IEnumerable<int> ElementsInOrder(OfficeXmlTree tree) {
        int root = tree.Root;
        int node = root;
        while (node != OfficeXmlTree.NoNode) {
            if (tree.KindOf(node) == OfficeXmlTreeNodeKind.Element) {
                yield return node;
                int child = tree.FirstChildOf(node);
                if (child != OfficeXmlTree.NoNode) {
                    node = child;
                    continue;
                }
            }
            while (node != root && tree.NextSiblingOf(node) == OfficeXmlTree.NoNode) node = tree.ParentOf(node);
            node = node == root ? OfficeXmlTree.NoNode : tree.NextSiblingOf(node);
        }
    }

    /// <summary>The bytes of the last save, and the state of every part they were written from.</summary>
    internal byte[]? LastSavedBytes { get; private set; }
    private OfficeOpcEditablePackage.EditState? _lastSavedState;

    internal void RecordSavedBytes(byte[] bytes) {
        LastSavedBytes = bytes;
        _lastSavedState = Package.CaptureEditState();
    }

    /// <summary>The package as it stands, reusing the last save's bytes when no part has changed since.</summary>
    internal byte[] CurrentBytes() {
        if (!IsChanged) return SourceBytes;
        if (LastSavedBytes != null && _lastSavedState != null && Package.MatchesEditState(_lastSavedState)) return LastSavedBytes;
        return ToBytes();
    }

    /// <summary>Records an edit, so the package is written from the model instead of copied.</summary>
    /// <summary>
    /// Set on the copy a disposed document keeps for reading retained elements. Edits to it are refused, since they would
    /// change nothing the caller can save.
    /// </summary>
    internal bool IsDisposedReadCopy { get; set; }

    internal void MarkChanged() {
        if (IsDisposedReadCopy) throw new ObjectDisposedException("WordDocument");
        _isChanged = true;
        LastSavedBytes = null;
        _lastSavedState = null;
    }

    /// <summary>
    /// Opens a Word document with a recognized main content type and <c>w:document</c> root; a Strict document opens in its
    /// Transitional form. A package that isn't one is rejected with <see cref="OfficeInvalidFileException"/>, and a part that isn't well-formed XML with <see cref="XmlException"/>.
    /// </summary>
    internal static WordPackageModel Open(byte[] bytes, long maximumCharactersInPart, OfficeOpenXmlPackageOptions? settings = null) =>
        Open(new MemoryStream(bytes, 0, bytes.Length, writable: false, publiclyVisible: true), bytes,
            maximumCharactersInPart, settings, encodedSourceBytes: null);

    /// <summary>
    /// Opens the package over <paramref name="source"/>, a readable, seekable stream the model takes and disposes. Parts
    /// are read from it as they are used; the stream must stay readable and unchanged until the model is disposed.
    /// </summary>
    internal static WordPackageModel Open(Stream source, long maximumCharactersInPart, OfficeOpenXmlPackageOptions? settings = null) =>
        Open(source, bytes: null, maximumCharactersInPart, settings, encodedSourceBytes: null);

    private static WordPackageModel Open(Stream source, byte[]? bytes, long maximumCharactersInPart,
        OfficeOpenXmlPackageOptions? settings, byte[]? encodedSourceBytes) {
        if (source.Length < 4) {
            source.Dispose();
            throw Malformed("The package is too short to be a Word document.");
        }
        OfficeOpcEditablePackage? editable = null;
        WordPackageModel? model = null;
        try {
            string main;
            bool hasPackageSignatures;
            bool advertisesSignatures;
            bool hasApplicationSignature;
            try {
                using OfficeOpcPackage package = OfficeOpcPackage.Open(source, leaveOpen: true);
                main = FindMainPart(package, maximumCharactersInPart, out hasPackageSignatures, out advertisesSignatures, out hasApplicationSignature);
                source.Position = 0;
                // Every XML part read later, such as notes and comments, is held to the same limit.
                editable = OfficeOpcEditablePackage.Open(source, maximumCharactersInPart, leaveOpen: true, poolTrees: true);
            } catch (Exception exception) when (IsPackageReadFailure(exception)) {
                throw Malformed("The package can't be opened as a Word document: " + exception.Message, exception);
            }
            WordMarkupCompatibility.Apply(editable, main, settings);
            if (!hasPackageSignatures) OfficeOpenXmlChartWriter.RemoveRefusedBubbleElements(editable);
            model = new WordPackageModel(bytes, source, editable, main) {
                _encodedSourceBytes = encodedSourceBytes,
                MaximumCharactersInPart = maximumCharactersInPart,
                // Styles are shared by key of the source bytes, which a package read over a stream doesn't hold.
                _sharesSourceStyles = bytes != null
                    && (settings == null || settings.MarkupCompatibilityMode == OfficeOpenXmlMarkupCompatibilityMode.NoProcess),
                HasPackageSignatureMarkup = hasPackageSignatures,
                AdvertisesXmlSignatures = advertisesSignatures,
                HasApplicationSignatureMetadata = hasApplicationSignature
            };
            model.EnsureWithinCharacterLimit(atSave: false);
            // The main part is parsed now, so a document whose markup can't be read fails at load.
            OfficeXmlTree document = model.Document;
            if (!document.IsElement(document.Root, OfficeXmlNamespaces.WordprocessingML, "document")) {
                throw Malformed("The main document part does not hold a w:document element.");
            }
            if (document.UriIdOf(document.Root) != OfficeXmlNamespaces.TransitionalUriId(OfficeXmlNamespaces.WordprocessingML) || WordStrictPackage.DeclaresStrict(document)) {
                // A Strict document is edited and saved in its Transitional form; signatures still check the bytes read.
                byte[] strict = model.SourceBytes;
                model.Dispose();
                model = null;
                byte[]? transitional = encodedSourceBytes == null ? WordStrictPackage.Translate(strict) : null;
                if (transitional == null) throw Malformed("The Strict document can't be read in its Transitional form.");
                return Open(new MemoryStream(transitional, 0, transitional.Length, writable: false, publiclyVisible: true),
                    transitional, maximumCharactersInPart, settings, strict);
            }
            _ = model.Body;
            return model;
        } catch {
            if (model != null) model.Dispose();
            else {
                editable?.Dispose();
                source.Dispose();
            }
            throw;
        }
    }

    /// <summary>Opens an independent copy of a default package.</summary>
    internal static WordPackageModel Open(WordPackageSeed seed) {
        MemoryStream source = seed.Package.OpenBytes();
        return new WordPackageModel(seed.Bytes, source, OfficeOpcEditablePackage.Open(seed.Package, source, leaveOpen: true),
            WordDefaultPackage.Main) { _sharesSourceStyles = true, IsNewDocument = true };
    }

    private static bool IsPackageReadFailure(Exception exception) =>
        !OfficeInputFailure.Is(exception) && exception is not OfficePackageSecurityException and not OfficeLimitExceededException
        && exception is InvalidDataException or XmlException or IOException or ArgumentException or FormatException
            or NotSupportedException or InvalidOperationException or OverflowException;

    private static OfficeInvalidFileException Malformed(string message, Exception? innerException = null) =>
        OfficeInvalidFile.Package(message, innerException);

    private static string FindMainPart(OfficeOpcPackage package, long maximumCharactersInPart,
        out bool hasPackageSignatures, out bool advertisesSignatures, out bool hasApplicationSignature) {
        hasApplicationSignature = false;
        hasPackageSignatures = false;
        // Content types that declare XML signatures keep the signature save policy even when no origin holds them.
        advertisesSignatures = package.DeclaresContentType(OfficeOpcContentTypes.DigitalSignatureXmlSignature);
        foreach (var relationship in package.GetRelationships(null)) {
            if (relationship.Type != OfficeOpcRelationshipTypes.DigitalSignatureOrigin || relationship.IsExternal) continue;
            // A signature chain that names a part the package lacks, or a part of another type, is not a package
            // Word opens.
            if (!IsTargetOfType(package, relationship.TargetPartName, OfficeOpcContentTypes.DigitalSignatureOrigin)) {
                throw Malformed("The digital signature origin relationship does not point to a signature origin part.");
            }
            foreach (var signature in package.GetRelationships(relationship.TargetPartName)) {
                if (signature.Type == OfficeOpcRelationshipTypes.DigitalSignature && !signature.IsExternal &&
                    !IsTargetOfType(package, signature.TargetPartName, OfficeOpcContentTypes.DigitalSignatureXmlSignature)) {
                    throw Malformed("A digital signature relationship does not point to an XML signature part.");
                }
            }
            hasPackageSignatures = true;
        }
        string? main = package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType);
        if (main == null || !package.PartExists(main)) throw Malformed("The package has no main document part.");
        if (WordFormatCatalog.GetOpenXmlDescriptor(package.GetContentType(main)) == null) {
            throw Malformed("The main part's content type '" + package.GetContentType(main) + "' is not a Word document type.");
        }
        string? application = package.GetRelatedPartName(null, OfficeOpcRelationshipTypes.ExtendedProperties);
        if (application != null && package.PartExists(application)) {
            hasApplicationSignature = HasDigitalSignatureFlag(package, application);
        }
        return main;
    }

    private static bool IsTargetOfType(OfficeOpcPackage package, string? target, string contentType) =>
        target != null && package.PartExists(target) &&
        string.Equals(package.GetContentType(target), contentType, StringComparison.OrdinalIgnoreCase);

    private static bool HasDigitalSignatureFlag(OfficeOpcPackage package, string application) {
        OfficeXmlPullReader reader = package.OpenXml(application, out OfficePooledBytes content, processMarkupCompatibility: false);
        using (content) {
            while (reader.Read()) {
                if (reader.NodeKind == OfficeXmlNodeKind.StartElement && reader.Depth == 2
                    && reader.IsElement(OfficeXmlNamespaces.ExtendedProperties, "DigSig")) {
                    return true;
                }
            }
        }
        return false;
    }

    /// <summary>The package as it stands: the loaded bytes when nothing changed, otherwise the package written again.</summary>
    internal byte[] ToBytes() {
        if (!IsChanged) return SourceBytes;
        return Write(long.MaxValue);
    }

    /// <summary>Writes the package into one array, within <paramref name="maximumBytes"/>.</summary>
    internal byte[] Write(long maximumBytes) {
#if NET8_0_OR_GREATER
        // Pooled chunks spare a buffer that doubles, and is copied, while a package with images is written.
        using var output = new OfficePooledWriteStream();
#else
        using var output = new MemoryStream((int)Math.Min(SaveCapacity, maximumBytes));
#endif
        using (var limited = new OfficeLimitedWriteStream(output, maximumBytes, leaveOpen: true, seekable: true)) Package.Save(limited);
        return output.ToArray();
    }

    /// <summary>Writes the package to <paramref name="destination"/>.</summary>
    internal void Save(Stream destination) => Package.Save(destination);

    public void Dispose() {
        Package.Dispose();
        _source.Dispose();
    }
}
