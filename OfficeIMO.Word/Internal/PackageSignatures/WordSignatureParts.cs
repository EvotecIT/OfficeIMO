using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Security;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>The package relationships and parts used by Word's signature validation.</summary>
internal sealed class WordSignatureParts : IDisposable {
    private const string OriginRelationshipType = WordPackageModel.DigitalSignatureOriginRelationshipType;
    private const string SignatureRelationshipType = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature";
    private const string ApplicationRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "extended-properties";

    private readonly OfficeOpcPackage _package;
    private readonly OfficeZipPackageReader _zip;
    private readonly Stream _stream;
    private readonly bool _ownsStream;
    private readonly int _maxPackageParts;
    private readonly long _maxPartBytes;
    private readonly IOfficeSecurityProvider? _provider;
    private OfficePackageSignatureArchive? _archive;

    internal WordSignatureParts(byte[] bytes, int maxPackageParts, long maxPartBytes, IOfficeSecurityProvider? provider = null)
        : this(new MemoryStream(bytes, writable: false), maxPackageParts, maxPartBytes, provider, ownsStream: true) { }

    internal WordSignatureParts(Stream stream, int maxPackageParts, long maxPartBytes, IOfficeSecurityProvider? provider = null, bool ownsStream = false) {
        _stream = stream;
        _ownsStream = ownsStream;
        _maxPackageParts = maxPackageParts;
        _maxPartBytes = maxPartBytes;
        _provider = provider;
        OfficeZipPackageReader? opened = null;
        try {
            stream.Position = 0;
            OfficeZipPackageReader zip = opened = OfficeZipPackageReader.Open(stream, leaveOpen: true, maximumEntries: maxPackageParts,
                createEntryLimitException: limit => new OfficePackageSignatureResourceLimitException("The OPC package contains more than " + limit + " entries."));
            _package = OfficeOpcPackage.OpenFromParts(zip.Names, zip.Count,
                name => {
                    if (zip.TryGetLength(name, out long length) && length > maxPartBytes &&
                        OfficeAsciiIgnoreCaseComparer.Instance.Equals(OfficeOpcPackage.GetPartIdentity("/" + name), "/[Content_Types].xml"))
                        throw new OfficePackageSignatureResourceLimitException("The OPC content-types catalog exceeds the " + maxPartBytes + " byte limit.");
                    return zip.TryRead(name, out OfficePooledBytes bytes) ? bytes : throw new InvalidDataException("The OPC package member '" + name + "' is missing.");
                },
                name => zip.TryGetLength(name, out long memberLength) ? memberLength : null,
                validateMetadata: false);
            _zip = zip;
        } catch {
            opened?.Dispose();
            if (ownsStream) stream.Dispose();
            throw;
        }
    }

    internal OfficePackageSignatureArchive Archive {
        get {
            if (_archive == null) {
                _stream.Position = 0;
                _archive = new OfficePackageSignatureArchive(_stream, ownsStream: false, _maxPackageParts, _maxPartBytes, _provider);
            }
            return _archive;
        }
    }

    internal bool ContainsPart(string name) => _package.PartExists(name);

    internal Part? Origin => Children(null).FirstOrDefault(part => part.RelationshipType == OriginRelationshipType);

    internal bool HasApplicationMetadata {
        get {
            string? name = _package.GetRelatedPartName(null, ApplicationRelationshipType);
            if (name == null || !_package.PartExists(name)) return false;
            if (_package.GetPartLength(name) > _maxPartBytes)
                throw new OfficePackageSignatureResourceLimitException("The OPC application properties exceed the " + _maxPartBytes + " byte limit.");
            OfficeXmlPullReader reader = _package.OpenXml(name, out OfficePooledBytes content, processMarkupCompatibility: false);
            using (content) {
                return ReadApplicationMetadata(reader);
            }
        }
    }

    internal static bool ReadApplicationMetadata(OfficeXmlPullReader reader) {
        while (reader.Read()) {
            if (reader.NodeKind == OfficeXmlNodeKind.StartElement && reader.Depth == 2 &&
                reader.IsElement(OfficeXmlNamespaces.ExtendedProperties, "DigSig")) return true;
        }
        return false;
    }

    private IEnumerable<Part> Children(string? partName) {
        string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(partName);
        if (!_package.PartExists(relationshipsPart)) yield break;
        if (_package.GetPartLength(relationshipsPart) > Math.Max(_maxPartBytes, 4L * 1024 * 1024))
            throw new OfficePackageSignatureResourceLimitException("The OPC relationship part '" + relationshipsPart + "' exceeds the configured byte limit.");
        foreach (OfficeOpcRelationship relationship in _package.GetRelationships(partName)) {
            string? target = relationship.TargetPartName;
            if (target == null || !_package.PartExists(target)) continue;
            yield return new Part(this, target, relationship.Id, relationship.Type);
        }
    }

    public void Dispose() {
        _package.Dispose();
        _archive?.Dispose();
        _zip.Dispose();
        if (_ownsStream) _stream.Dispose();
    }

    internal sealed class Part {
        private readonly WordSignatureParts _source;

        internal Part(WordSignatureParts source, string name, string relationshipId, string relationshipType) {
            _source = source;
            Uri = name;
            RelationshipId = relationshipId;
            RelationshipType = relationshipType;
        }

        internal string Uri { get; }
        internal string RelationshipId { get; }
        internal string RelationshipType { get; }
        internal string ContentType => _source._package.GetContentType(Uri) ?? "";
        internal long Length => _source._package.GetPartLength(Uri);
        internal IEnumerable<Part> Parts => _source.Children(Uri);
        internal IEnumerable<Part> XmlSignatureParts => Parts.Where(part => part.RelationshipType == SignatureRelationshipType);
        internal OfficePooledBytes ReadPooled(long maxBytes) {
            if (Length > maxBytes)
                throw new InvalidDataException("The OPC package part '" + Uri + "' exceeds the " + maxBytes + " byte limit.");
            return _source._package.ReadPart(Uri);
        }

        internal byte[] Read(long maxBytes) {
            using OfficePooledBytes content = ReadPooled(maxBytes);
            byte[] bytes = new byte[content.Length];
            Buffer.BlockCopy(content.Array, 0, bytes, 0, content.Length);
            return bytes;
        }
    }
}
