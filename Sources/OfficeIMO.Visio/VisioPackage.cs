using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using Xml = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces;

namespace OfficeIMO.Visio;

/// <summary>
/// A Visio package over the shared Open Packaging Conventions layer. The Visio model reads and writes its parts as
/// streams, so this exposes parts, relationships and the two core properties the model keeps.
/// </summary>
internal sealed class VisioPackage : IDisposable {
    private const string CorePropertiesPartName = "/docProps/core.xml";
    private static readonly XNamespace CoreNamespace = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
    private static readonly XNamespace DublinCoreNamespace = "http://purl.org/dc/elements/1.1/";

    private readonly OfficeOpcEditablePackage _package;
    private readonly Dictionary<string, RelationshipIndex> _relationships = new(StringComparer.Ordinal);
    // Set only when overrides for names that differ in case disagree; a part then takes the type of its own spelling.
    private Dictionary<string, string>? _exactContentTypes;

    private VisioPackage(OfficeOpcEditablePackage package) => _package = package;

    internal static VisioPackage Create() => new(OfficeOpcEditablePackage.Create());

    /// <summary>Opens a package from a readable, seekable stream that stays open until the package is disposed.</summary>
    /// <exception cref="InvalidDataException">The ZIP archive, its content types or a part name is malformed.</exception>
    internal static VisioPackage Open(Stream source) {
        OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(source, leaveOpen: true);
        try {
            var result = new VisioPackage(package);
            // Assembly looks up content types, which parses the catalog, so its size is checked first.
            result.EnsureMetadataLength(OfficeOpcEditablePackage.ContentTypesPartName);
            result.EnsureMetadataPieceLengths();
            package.AssembleInterleavedParts(CancellationToken.None);
            result._exactContentTypes = VisioPackageMetadata.ReadContentTypes(package.ContentTypes);
            return result;
        } catch {
            package.Dispose();
            throw;
        }
    }

    /// <summary>The parts in name order, without the content-types catalog.</summary>
    internal IEnumerable<VisioPackagePart> Parts => _package.PartNames
        .Where(name => IsPart(name))
        .OrderBy(name => name, StringComparer.OrdinalIgnoreCase)
        .Select(name => new VisioPackagePart(this, name));

    internal bool PartExists(string name) => _package.GetPartName(name) is { } stored && IsPart(stored);

    /// <exception cref="InvalidDataException">The package has no such part.</exception>
    internal VisioPackagePart GetPart(string name) =>
        _package.GetPartName(name) is { } stored && IsPart(stored)
            ? new VisioPackagePart(this, stored)
            : throw new InvalidDataException("The Visio package has no part '" + name + "'.");

    /// <summary>Adds an empty part. Its content type becomes an override unless the extension's default already says it.</summary>
    internal VisioPackagePart CreatePart(string name, string contentType) {
        _package.CreateBinaryPart(name, null, Array.Empty<byte>());
        if (!string.Equals(_package.GetContentType(name), contentType, StringComparison.OrdinalIgnoreCase)) _package.SetOverride(name, contentType);
        return new VisioPackagePart(this, name);
    }

    internal void AddDefaultContentType(string extension, string contentType) => _package.AddDefaultContentType(extension, contentType);

    /// <summary>Removes a part with its own relationships. Relationships that point to it stay.</summary>
    internal void DeletePart(string name) {
        _package.DeletePart(OfficeOpcPartNames.GetRelationshipsPartName(name));
        _package.DeletePart(name);
    }

    internal string GetContentType(string name) =>
        _exactContentTypes != null && _package.GetPartName(name) is { } stored && _exactContentTypes.TryGetValue(stored, out string? exact)
            ? exact
            : _package.GetContentType(name) ?? string.Empty;

    /// <summary>The current bytes of a part. Stored parts are decoded on demand and checked against their ZIP entry.</summary>
    internal Stream OpenRead(string name) => _package.OpenPartRead(name);

    /// <summary>A stream that replaces the content of a part when it is closed.</summary>
    internal Stream OpenWrite(string name) => new PartWriteStream(_package, name);

    /// <summary>The relationships of a part, or of the package for null, in stored order.</summary>
    /// <exception cref="InvalidDataException">A relationship repeats an id or has no target.</exception>
    internal IReadOnlyList<OfficeOpcRelationship> GetRelationships(string? source) => GetRelationshipIndex(source).All;

    /// <exception cref="InvalidDataException">The source has no relationship with this id.</exception>
    internal OfficeOpcRelationship GetRelationship(string? source, string id) =>
        GetRelationshipIndex(source).ById.TryGetValue(id, out OfficeOpcRelationship? relationship)
            ? relationship
            : throw new InvalidDataException("The Visio part '" + (source ?? "/") + "' has no relationship '" + id + "'.");

    internal IEnumerable<OfficeOpcRelationship> GetRelationships(string? source, string type) =>
        GetRelationships(source).Where(relationship => string.Equals(relationship.Type, type, StringComparison.Ordinal));

    /// <param name="source">The part that owns the relationship, or null for the package.</param>
    /// <param name="type">The relationship type.</param>
    /// <param name="target">The target as it is stored: a part name, a path relative to the source, or an external address.</param>
    /// <param name="id">The relationship id, or null for the next free one.</param>
    /// <param name="external">Whether the target is outside the package.</param>
    internal string CreateRelationship(string? source, string type, string target, string? id = null, bool external = false) =>
        _package.AddRelationship(source, type, target, external, id);

    internal void DeleteRelationship(string? source, string id) {
        OfficeXmlTree tree = _package.GetRelationships(source);
        for (int node = tree.FindChild(tree.Root, Xml.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
            node = tree.FindNextSibling(node, Xml.PackageRelationships, "Relationship")) {
            if (!string.Equals(tree.GetAttribute(node, Xml.None, "Id"), id, StringComparison.Ordinal)) continue;
            tree.Remove(node);
            return;
        }
    }

    /// <summary>The part an internal relationship points to.</summary>
    /// <exception cref="InvalidDataException">The relationship is external, or its target is not a part of the package.</exception>
    internal VisioPackagePart GetTargetPart(OfficeOpcRelationship relationship) => GetPart(GetTargetName(relationship));

    /// <summary>The part name an internal relationship points to, whether or not the part exists.</summary>
    internal static string GetTargetName(OfficeOpcRelationship relationship) => relationship.TargetPartName
        ?? throw new InvalidDataException("The relationship '" + relationship.Id + "' does not target a package part.");

    /// <summary>The title and creator stored in the core-properties part, null for one the package does not have, and its other properties.</summary>
    internal (string? Title, string? Creator, IReadOnlyList<XElement> Others) ReadCoreProperties(CancellationToken cancellationToken = default, long maxXmlCharacters = long.MaxValue) {
        OfficeOpcRelationship[] relationships = GetRelationships(null, OfficeOpcRelationshipTypes.CoreProperties).ToArray();
        if (relationships.Length == 0) return (null, null, Array.Empty<XElement>());
        if (relationships.Length > 1) throw new InvalidDataException("A Visio package may have only one core-properties part.");
        XElement? root = VisioDocument.LoadPackageXml(GetTargetPart(relationships[0]), "Visio core properties", cancellationToken,
            maxXmlCharacters, preserveWhitespace: true).Root;
        if (root?.Name != CoreNamespace + "coreProperties") throw new InvalidDataException("The Visio core-properties part has an unexpected root element.");
        return (Read("title"), Read("creator"), root.Elements()
            .Where(element => element.Name != DublinCoreNamespace + "title" && element.Name != DublinCoreNamespace + "creator").ToArray());

        string? Read(string name) {
            XElement[] elements = root.Elements(DublinCoreNamespace + name).ToArray();
            if (elements.Length > 1 || elements.Any(element => element.HasElements))
                throw new InvalidDataException("The Visio core property '" + name + "' is repeated or is not plain text.");
            return elements.Length == 0 ? null : elements[0].Value;
        }
    }

    /// <summary>Writes the title, the creator and the other properties to the core-properties part, adding the part when the package has none.</summary>
    internal void WriteCoreProperties(string? title, string? creator, IReadOnlyList<XElement> others) {
        if (!PartExists(CorePropertiesPartName)) {
            CreatePart(CorePropertiesPartName, OfficeOpcContentTypes.CoreProperties);
            CreateRelationship(null, OfficeOpcRelationshipTypes.CoreProperties, CorePropertiesPartName);
        }
        using XmlWriter writer = XmlWriter.Create(OpenWrite(CorePropertiesPartName), new XmlWriterSettings {
            Encoding = new UTF8Encoding(false), CloseOutput = true
        });
        writer.WriteStartDocument();
        writer.WriteStartElement("cp", "coreProperties", CoreNamespace.NamespaceName);
        writer.WriteAttributeString("xmlns", "dc", null, DublinCoreNamespace.NamespaceName);
        writer.WriteAttributeString("xmlns", "dcterms", null, "http://purl.org/dc/terms/");
        writer.WriteAttributeString("xmlns", "dcmitype", null, "http://purl.org/dc/dcmitype/");
        writer.WriteAttributeString("xmlns", "xsi", null, "http://www.w3.org/2001/XMLSchema-instance");
        if (title != null) writer.WriteElementString("title", DublinCoreNamespace.NamespaceName, title);
        if (creator != null) writer.WriteElementString("creator", DublinCoreNamespace.NamespaceName, creator);
        foreach (XElement other in others) other.WriteTo(writer);
        writer.WriteEndElement();
        writer.WriteEndDocument();
    }

    internal void Save(Stream destination) => _package.Save(destination);

    public void Dispose() => _package.Dispose();

    // An item without a content type is not a package part.
    private bool IsPart(string name) =>
        !string.Equals(name, OfficeOpcEditablePackage.ContentTypesPartName, StringComparison.OrdinalIgnoreCase) && _package.GetContentType(name) != null;

    // The catalog and the relationship parts are read whole, so they share the size cap of the other XML parts.
    // Those stored as interleaved pieces are checked while they are assembled.
    private void EnsureMetadataLength(string name) {
        if (_package.TryGetStoredLength(name, out long length) && length > VisioDocument.MaxPackageXmlPartBytes)
            throw MetadataLimit($"The Visio package part '{name}' exceeds {VisioDocument.MaxPackageXmlPartBytes} bytes.", length);
    }

    // The catalog and relationship parts stored as interleaved pieces share the same cap across all their pieces.
    private void EnsureMetadataPieceLengths() {
        var lengths = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
        foreach (string piece in _package.PartNames.Where(OfficeIMO.Core.Internal.OfficeOpcPieceAssembler.HasPieceSuffix).ToArray()) {
            string name = OfficeOpcPackage.GetPartIdentity(piece.Substring(0, piece.LastIndexOf('/')));
            if (!name.Equals(OfficeOpcEditablePackage.ContentTypesPartName, StringComparison.OrdinalIgnoreCase)
                && OfficeOpcPartNames.GetRelationshipSourceDirectory(name) == null) continue;
            lengths.TryGetValue(name, out long total);
            if (!_package.TryGetStoredLength(piece, out long length)) throw new InvalidDataException($"The Visio package part '{name}' has no stored length.");
            if (length > VisioDocument.MaxPackageXmlPartBytes - total)
                throw MetadataLimit($"The package part '{name}' exceeds {VisioDocument.MaxPackageXmlPartBytes} bytes.", total + length);
            lengths[name] = total + length;
        }
    }

    private static OfficeLimitExceededException MetadataLimit(string message, long actual) =>
        new(OfficeLimitOwners.Visio, nameof(VisioDocument.MaxPackageXmlPartBytes), VisioDocument.MaxPackageXmlPartBytes, actual, message);

    // A page or master index resolves one relationship per entry, so the list is read and checked once. The index holds
    // only while the relationships part has the content it was read from.
    private RelationshipIndex GetRelationshipIndex(string? source) {
        string key = source ?? "/";
        string partName = OfficeOpcPartNames.GetRelationshipsPartName(source);
        if (_relationships.TryGetValue(key, out RelationshipIndex? index) &&
            ReferenceEquals(index.Content, _package.GetPartContentState(partName, out int version)) && index.Version == version) return index;
        EnsureMetadataLength(partName);
        var relationships = new List<OfficeOpcRelationship>();
        var byId = new Dictionary<string, OfficeOpcRelationship>(StringComparer.Ordinal);
        // Without a content type the item is not a part, so it says nothing about the source.
        if (PartExists(partName)) {
            if (!VisioPackageMetadata.IsRelationshipsContentType(GetContentType(partName)))
                throw new InvalidDataException("The Visio package part '" + partName + "' does not have the relationships content type.");
            byId = VisioPackageMetadata.ReadRelationships(_package.GetXml(partName), partName, relationships);
        }
        // Reading parses the part, so its state is taken afterwards.
        object? content = _package.GetPartContentState(partName, out version);
        index = new RelationshipIndex(relationships, byId, content, version);
        _relationships[key] = index;
        return index;
    }

    private sealed class RelationshipIndex(IReadOnlyList<OfficeOpcRelationship> all, Dictionary<string, OfficeOpcRelationship> byId,
        object? content, int version) {
        internal IReadOnlyList<OfficeOpcRelationship> All { get; } = all;
        internal Dictionary<string, OfficeOpcRelationship> ById { get; } = byId;
        internal object? Content { get; } = content;
        internal int Version { get; } = version;
    }

    private sealed class PartWriteStream(OfficeOpcEditablePackage package, string name) : MemoryStream {
        private bool _closed;

        protected override void Dispose(bool disposing) {
            if (disposing && !_closed) {
                _closed = true;
                package.ReplacePart(name, GetBuffer(), checked((int)Length));
            }
            base.Dispose(disposing);
        }
    }
}

/// <summary>One part of a <see cref="VisioPackage"/>, addressed by its absolute part name.</summary>
internal sealed class VisioPackagePart {
    internal VisioPackagePart(VisioPackage package, string name) {
        Package = package;
        Name = name;
    }

    internal VisioPackage Package { get; }
    internal string Name { get; }
    internal string ContentType => Package.GetContentType(Name);

    internal Stream OpenRead() => Package.OpenRead(Name);
    internal Stream OpenWrite() => Package.OpenWrite(Name);

    internal IReadOnlyList<OfficeOpcRelationship> GetRelationships() => Package.GetRelationships(Name);
    internal IEnumerable<OfficeOpcRelationship> GetRelationships(string type) => Package.GetRelationships(Name, type);

    /// <exception cref="InvalidDataException">The part has no relationship with this id.</exception>
    internal OfficeOpcRelationship GetRelationship(string id) => Package.GetRelationship(Name, id);

    internal string CreateRelationship(string type, string target, string? id = null, bool external = false) =>
        Package.CreateRelationship(Name, type, target, id, external);
}
