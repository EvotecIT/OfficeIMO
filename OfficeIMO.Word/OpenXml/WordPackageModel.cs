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
    private const string CustomPropertiesRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "custom-properties";
    private const string ExtendedPropertiesRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "extended-properties";
    private const string CompatibilityMetadataPart = "/OfficeIMOCompatibility/SourceMetadata";
    private const string CompatibilityPayloadPart = "/OfficeIMOCompatibility/SourcePayload";
    private const string XmlSignatureContentType = "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml";
    private const long MaximumApplicationPropertiesBytes = 4 * 1024 * 1024;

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
    internal WordOwnedStyles Styles => _styles ??= _stylesEdited ? WordOwnedStyles.Read(this)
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

    internal bool HasApplicationSignatureMetadata { get; set; }
    internal bool HasPackageSignatureMarkup { get; set; }
    internal bool HasSignatureMarkup => HasApplicationSignatureMetadata || HasPackageSignatureMarkup;

    internal OfficeXmlNode ApplicationPropertiesRoot(bool create) =>
        PackagePropertyRoot(ExtendedPropertiesRelationshipType, "/docProps/app.xml",
            "application/vnd.openxmlformats-officedocument.extended-properties+xml",
            OfficeXmlNamespaces.ExtendedProperties, "Properties", create);

    /// <summary>The application (extended) properties part, or null when the package has none.</summary>
    internal string? ApplicationPropertiesPartName =>
        WordOwnedSave.RelatedParts(this, null, new[] { ExtendedPropertiesRelationshipType }).FirstOrDefault();

    /// <summary>
    /// Returns the application properties when the owned XML differs from the encoded part, including content that
    /// replaced the part without being parsed.
    /// </summary>
    internal OfficeXmlTree? PendingApplicationProperties {
        get {
            string? part = ApplicationPropertiesPartName;
            if (part == null) return null;
            if (Package.GetParsedXml(part) is { } tree) return tree.IsChanged ? tree : null;
            using var pending = new MemoryStream();
            if (!Package.TryWritePendingPart(part, pending)) return null;
            return OfficeXmlTree.Parse(pending.GetBuffer(), (int)pending.Length, Package.Namespaces);
        }
    }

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
    internal static WordPackageModel? TryOpen(byte[] bytes, long maximumCharactersInPart) {
        if (bytes.Length < 4) return null;
        var source = new MemoryStream(bytes, 0, bytes.Length, writable: false, publiclyVisible: true);
        OfficeOpcEditablePackage? editable = null;
        try {
            string? main;
            bool hasPackageSignatures;
            bool hasApplicationSignature;
            using (OfficeOpcPackage package = OfficeOpcPackage.Open(source, leaveOpen: true)) {
                main = FindMainPart(package, maximumCharactersInPart, out hasPackageSignatures, out hasApplicationSignature);
            }
            if (main == null) {
                source.Dispose();
                return null;
            }
            source.Position = 0;
            editable = OfficeOpcEditablePackage.Open(source, leaveOpen: true, poolTrees: true);
            var model = new WordPackageModel(bytes, source, editable, main) {
                HasPackageSignatureMarkup = hasPackageSignatures,
                HasApplicationSignatureMetadata = hasApplicationSignature
            };
            // The main part is parsed now, so a part the owned reader can't parse goes to the SDK at load. Strict markup
            // goes through the SDK too, which translates it.
            OfficeXmlTree document = model.Document;
            if (!document.IsElement(document.Root, OfficeXmlNamespaces.WordprocessingML, "document")
                || document.UriIdOf(document.Root) != OfficeXmlNamespaces.TransitionalUriId(OfficeXmlNamespaces.WordprocessingML)) {
                model.Dispose();
                return null;
            }
            _ = model.Body;
            return model;
        } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException
            or ArgumentException or FormatException or NotSupportedException or InvalidOperationException or OverflowException) {
            editable?.Dispose();
            source.Dispose();
            return null;
        }
    }

    private static string? FindMainPart(OfficeOpcPackage package, long maximumCharactersInPart,
        out bool hasPackageSignatures, out bool hasApplicationSignature) {
        hasApplicationSignature = false;
        var origins = package.GetRelationships(null).Where(relationship =>
            relationship.Type == DigitalSignatureOriginRelationshipType).ToArray();
        string? origin = origins.Length == 1 ? package.GetRelatedPartName(null, DigitalSignatureOriginRelationshipType) : null;
        hasPackageSignatures = origin != null && package.PartExists(origin) &&
            string.Equals(package.GetContentType(origin), WordPackageSignatureMarkup.OriginContentType, StringComparison.OrdinalIgnoreCase);
        // A broken origin chain or an orphaned signature still follows the package's existing save policy.
        if (!hasPackageSignatures && (origins.Length != 0 || package.DeclaresContentType(XmlSignatureContentType))) return null;
        if (origin != null && package.GetRelationships(origin).Any(relationship =>
                relationship.Type == WordPackageSignatureMarkup.SignatureRelationshipType &&
                (relationship.IsExternal || relationship.TargetPartName is not { } target ||
                    !package.PartExists(target) ||
                    !string.Equals(package.GetContentType(target), XmlSignatureContentType, StringComparison.OrdinalIgnoreCase)))) return null;
        // A package carrying a compatibility source keeps it through the SDK path, which restores it on save.
        if (package.PartExists(CompatibilityMetadataPart) && package.PartExists(CompatibilityPayloadPart)) return null;
        string? main = package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType);
        if (main == null || !package.PartExists(main)
            || WordFormatCatalog.GetOpenXmlDescriptor(package.GetContentType(main)) == null) {
            return null;
        }
        // A UTF-8 part has no more characters than bytes, so one within the limit in bytes is within it in characters.
        // Any XML part may be parsed later (headers and notes at save), so every one has to be within the limit.
        if (maximumCharactersInPart > 0 && package.HasXmlPartLongerThan(maximumCharactersInPart)) return null;
        string? application = package.GetRelatedPartName(null, ExtendedPropertiesRelationshipType);
        if (application != null && package.PartExists(application)) {
            long length = package.GetPartLength(application);
            if (length > MaximumApplicationPropertiesBytes) return null;
            hasApplicationSignature = HasDigitalSignatureFlag(package, application);
        }
        return main;
    }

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
