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
    internal const string DigitalSignatureOriginRelationshipType = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
    internal const string CustomPropertiesRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "custom-properties";
    internal const string ExtendedPropertiesRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "extended-properties";
    private const string XmlSignatureContentType = "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml";

    private readonly MemoryStream _source;
    private OfficeXmlTree? _document;
    private OfficeXmlTree? _settings;
    private int _body = OfficeXmlTree.NoNode;

    private WordPackageModel(byte[] sourceBytes, MemoryStream source, OfficeOpcEditablePackage package, string mainPartName) {
        SourceBytes = sourceBytes;
        _source = source;
        Package = package;
        MainPartName = mainPartName;
    }

    /// <summary>The bytes the package was loaded from.</summary>
    internal byte[] SourceBytes { get; }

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
            ? PackageRelatedParts(Package, ExtendedPropertiesRelationshipType)
                .Concat(MainRelatedParts(Package, MainPartName, RelationshipType("numbering")))
            : new[] { MainPartName }.Concat(PackageRelatedParts(Package, CustomPropertiesRelationshipType))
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
    internal byte[] EncodedSourceBytes { get; private init; } = Array.Empty<byte>();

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

    /// <summary>Whether the body has been brought to the state an SDK load leaves it in; see <see cref="WordOwnedEdits.PrepareBodyEdit"/>.</summary>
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
    internal bool HasSettings => WordOwnedSave.RelatedParts(this, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "settings").Any();

    /// <summary>Whether hidden-data removal took out the revision identifiers, so saving must not add new ones.</summary>
    internal bool RevisionIdentifiersRemoved { get; set; }

    internal bool HasApplicationSignatureMetadata { get; set; }
    internal bool HasPackageSignatureMarkup { get; set; }

    /// <summary>
    /// Whether the content types declare XML signatures without an origin part to hold them, which still makes the
    /// package one that saving may invalidate.
    /// </summary>
    internal bool AdvertisesXmlSignatures { get; set; }
    internal bool HasSignatureMarkup => HasApplicationSignatureMetadata || HasPackageSignatureMarkup || AdvertisesXmlSignatures;

    internal OfficeXmlNode ApplicationPropertiesRoot(bool create) =>
        PackagePropertyRoot(ExtendedPropertiesRelationshipType, "/docProps/app.xml",
            "application/vnd.openxmlformats-officedocument.extended-properties+xml",
            OfficeXmlNamespaces.ExtendedProperties, "Properties", create);

    /// <summary>The application (extended) properties part, or null when the package has none.</summary>
    internal string? ApplicationPropertiesPartName =>
        WordOwnedSave.RelatedParts(this, null, new[] { ExtendedPropertiesRelationshipType }).FirstOrDefault();

    internal bool HasCustomProperties => WordOwnedSave.RelatedParts(this, null, new[] { CustomPropertiesRelationshipType }).Any();

    internal OfficeXmlNode CustomPropertiesRoot(bool create) =>
        PackagePropertyRoot(CustomPropertiesRelationshipType, "/docProps/custom.xml",
            "application/vnd.openxmlformats-officedocument.custom-properties+xml",
            OfficeXmlNamespaces.CustomProperties, "Properties", create);

    private OfficeXmlNode PackagePropertyRoot(string relationshipType, string partName, string contentType,
        int namespaceId, string rootName, bool create) {
        string? existing = WordOwnedSave.RelatedParts(this, null, new[] { relationshipType }).FirstOrDefault();
        if (existing != null) {
            OfficeXmlTree tree = Package.GetXml(existing);
            return tree.IsElement(tree.Root, namespaceId, rootName) ? new OfficeXmlNode(tree, tree.Root) : default;
        }
        if (!create) return default;

        string candidate = partName;
        for (int index = 2; Package.PartExists(candidate); index++) {
            candidate = partName.Substring(0, partName.Length - 4)
                + index.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".xml";
        }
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
        string? part = WordOwnedSave.RelatedParts(this, relationship).FirstOrDefault();
        if (part != null) return Package.GetXml(part);
        if (!create) return null;
        string fileName = name + ".xml";
        for (int index = 2; Package.PartExists("/word/" + fileName); index++) {
            fileName = name + index.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".xml";
        }
        string partName = "/word/" + fileName;
        OfficeXmlTree tree = Package.CreateXmlPart(partName,
            "application/vnd.openxmlformats-officedocument.wordprocessingml." + name + "+xml",
            OfficeXmlNamespaces.WordprocessingML, name);
        Package.AddRelationship(MainPartName, relationship, OfficeOpcPartNames.GetRelativeTarget(MainPartName, partName));
        MarkChanged();
        return tree;
    }

    /// <summary>Whether the settings part has a top-level element named <paramref name="localName"/>.</summary>
    internal bool SettingsHave(string localName) {
        foreach (string part in WordOwnedSave.RelatedParts(this, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "settings")) {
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

    /// <summary>The bytes of the last save without the SDK, and the main part's version they were written from.</summary>
    internal byte[]? LastSavedBytes { get; set; }
    internal int LastSavedVersion { get; set; } = -1;

    /// <summary>The package as it stands, reusing the last save's bytes when nothing changed since.</summary>
    internal byte[] CurrentBytes() {
        if (!IsChanged) return SourceBytes;
        if (LastSavedBytes != null && IsDocumentParsed && Document.Version == LastSavedVersion &&
            !Package.HasChangedXml(Document)) return LastSavedBytes;
        return ToBytes();
    }

    /// <summary>Records an edit, so the package is written from the model instead of copied.</summary>
    internal void MarkChanged() {
        _isChanged = true;
        LastSavedBytes = null;
    }

    /// <summary>
    /// Opens a Transitional Word document with a recognized main content type and <c>w:document</c> root. Returns null for anything else, which
    /// the SDK then opens exactly as before.
    /// </summary>
    internal static WordPackageModel? TryOpen(byte[] bytes, long maximumCharactersInPart, OfficeOpenXmlLoadSettings? settings = null) =>
        TryOpen(bytes, maximumCharactersInPart, settings, encodedSourceBytes: null);

    private static WordPackageModel? TryOpen(byte[] bytes, long maximumCharactersInPart, OfficeOpenXmlLoadSettings? settings,
        byte[]? encodedSourceBytes) {
        if (bytes.Length < 4) return null;
        var source = new MemoryStream(bytes, 0, bytes.Length, writable: false, publiclyVisible: true);
        OfficeOpcEditablePackage? editable = null;
        XmlException? limitExceeded = null;
        try {
            string? main;
            bool hasPackageSignatures;
            bool advertisesSignatures;
            bool hasApplicationSignature;
            using (OfficeOpcPackage package = OfficeOpcPackage.Open(source, leaveOpen: true)) {
                main = FindMainPart(package, maximumCharactersInPart, out hasPackageSignatures, out advertisesSignatures, out hasApplicationSignature);
            }
            if (main == null) {
                source.Dispose();
                return null;
            }
            source.Position = 0;
            editable = OfficeOpcEditablePackage.Open(source, leaveOpen: true, poolTrees: true);
            WordMarkupCompatibility.Apply(editable, main, settings);
            var model = new WordPackageModel(bytes, source, editable, main) {
                EncodedSourceBytes = encodedSourceBytes ?? bytes,
                MaximumCharactersInPart = maximumCharactersInPart,
                _sharesSourceStyles = settings == null || settings.MarkupCompatibilityMode == OfficeOpenXmlMarkupCompatibilityMode.NoProcess,
                HasPackageSignatureMarkup = hasPackageSignatures,
                AdvertisesXmlSignatures = advertisesSignatures,
                HasApplicationSignatureMetadata = hasApplicationSignature
            };
            try {
                model.EnsureWithinCharacterLimit(atSave: false);
            } catch (XmlException exception) {
                model.Dispose();
                limitExceeded = exception;
                throw;
            }
            // The main part is parsed now, so a part the owned reader can't parse goes to the SDK at load.
            OfficeXmlTree document = model.Document;
            if (!document.IsElement(document.Root, OfficeXmlNamespaces.WordprocessingML, "document")) {
                model.Dispose();
                return null;
            }
            if (document.UriIdOf(document.Root) != OfficeXmlNamespaces.TransitionalUriId(OfficeXmlNamespaces.WordprocessingML)) {
                // A Strict document is edited and saved in its Transitional form; signatures still check the bytes read.
                model.Dispose();
                byte[]? transitional = encodedSourceBytes == null ? WordStrictPackage.Translate(bytes) : null;
                return transitional == null ? null : TryOpen(transitional, maximumCharactersInPart, settings, bytes);
            }
            _ = model.Body;
            return model;
        } catch (Exception exception) when (!ReferenceEquals(exception, limitExceeded) && exception is InvalidDataException or XmlException or IOException
            or ArgumentException or FormatException or NotSupportedException or InvalidOperationException or OverflowException) {
            editable?.Dispose();
            source.Dispose();
            return null;
        }
    }

    private static string? FindMainPart(OfficeOpcPackage package, long maximumCharactersInPart,
        out bool hasPackageSignatures, out bool advertisesSignatures, out bool hasApplicationSignature) {
        hasApplicationSignature = false;
        hasPackageSignatures = false;
        // Content types that declare XML signatures keep the signature save policy even when no origin holds them.
        advertisesSignatures = package.DeclaresContentType(XmlSignatureContentType);
        foreach (var relationship in package.GetRelationships(null)) {
            if (relationship.Type != DigitalSignatureOriginRelationshipType || relationship.IsExternal) continue;
            // A signature chain that names a part the package lacks, or a part of another type, is not a package
            // Word opens; it is rejected as before.
            if (!IsTargetOfType(package, relationship.TargetPartName, WordPackageSignatureMarkup.OriginContentType)) return null;
            foreach (var signature in package.GetRelationships(relationship.TargetPartName)) {
                if (signature.Type == WordPackageSignatureMarkup.SignatureRelationshipType && !signature.IsExternal &&
                    !IsTargetOfType(package, signature.TargetPartName, XmlSignatureContentType)) return null;
            }
            hasPackageSignatures = true;
        }
        string? main = package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType);
        if (main == null || !package.PartExists(main)
            || WordFormatCatalog.GetOpenXmlDescriptor(package.GetContentType(main)) == null) {
            return null;
        }
        string? application = package.GetRelatedPartName(null, ExtendedPropertiesRelationshipType);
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
        using var output = new MemoryStream(SourceBytes.Length + 4096);
        Package.Save(output);
        return output.ToArray();
    }

    /// <summary>Writes the package to <paramref name="destination"/>.</summary>
    internal void Save(Stream destination) => Package.Save(destination);

    public void Dispose() {
        Package.Dispose();
        _source.Dispose();
    }
}
