using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.IO;

namespace OfficeIMO.Xps;

/// <summary>A portable XPS/OpenXPS document sequence. Retains unmodified native package parts.</summary>
public sealed partial class XpsDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Xps;

    /// <summary>Releases the document. Its in-memory model holds no open files or streams.</summary>
    public void Dispose() { }

    private string? _filePath;
    /// <summary>Gets the associated path, or null for an in-memory document.</summary>
    public string? FilePath => _filePath;

    private readonly Dictionary<string, byte[]> _parts = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _types = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<XpsPage> _pages = new();
    private readonly Dictionary<string, Dictionary<string, int>> _linkTargets = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, int> _documentStarts = new(StringComparer.OrdinalIgnoreCase);
    private readonly XpsReadLimits _limits;
    private readonly string _sequence;
    private XElement _sequenceMarkup = null!;
    private readonly List<XpsFixedDocument> _documents = new();
    private readonly Dictionary<string, XpsFixedDocument> _documentCache = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, XpsPage> _pageCache = new(StringComparer.OrdinalIgnoreCase);
    private XpsDocument(XpsFormat format, XpsReadLimits limits, string sequence) {
        Format = format; _limits = limits; _sequence = sequence;
    }
    /// <summary>The markup dialect detected from the package relationship and sequence.</summary>
    public XpsFormat Format { get; }
    /// <summary>Pages in document-sequence order. Repeated references share one editable native page.</summary>
    public IReadOnlyList<XpsPage> Pages => _pages.AsReadOnly();
    /// <summary>Names of retained package parts, without a leading slash.</summary>
    public IReadOnlyCollection<string> PartNames => _parts.Keys.ToArray();
    /// <summary>Creates an empty native document with no external resources.</summary>
    /// <param name="options">The markup dialect to create; OpenXPS by default.</param>
    public static XpsDocument Create(XpsCreateOptions? options = null) {
        XpsFormat format = options?.Format ?? XpsFormat.OpenXps;
        if (!Enum.IsDefined(typeof(XpsFormat), format)) throw new ArgumentOutOfRangeException(nameof(options), "Unknown XPS format.");
        var result = new XpsDocument(format, new XpsReadLimits(), "FixedDocumentSequence.fdseq");
        XNamespace ns = XpsPackage.Namespace(format);
        result.PutXml(result._sequence, new XElement(ns + "FixedDocumentSequence", new XElement(ns + "DocumentReference", new XAttribute("Source", "/Documents/1/FixedDocument.fdoc"))), "fixeddocumentsequence");
        result.PutXml("Documents/1/FixedDocument.fdoc", new XElement(ns + "FixedDocument"), "fixeddocument");
        result._parts.Add("_rels/.rels", XpsPackage.Serialize(new XElement(XpsPackage.Relationships + "Relationships",
            new XElement(XpsPackage.Relationships + "Relationship", new XAttribute("Id", "rStart"), new XAttribute("Type", XpsPackage.StartRelationship(format)), new XAttribute("Target", "/" + result._sequence)))));
        result.ReadStructure(default);
        return result;
    }
    /// <summary>Loads from a file without retaining handles.</summary>
    public static XpsDocument Load(string path, XpsLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Xps, options?.OnReport, () => {
        string fullPath = Path.GetFullPath(path);
        cancellationToken.ThrowIfCancellationRequested();
        options ??= new XpsLoadOptions();
        long maxInputBytes = options.SnapshotMaxInputBytes();
        var limits = options.SnapshotLimits();
        using var stable = OfficeStableFileRead.TryOpen(fullPath);
        XpsDocument document;
        if (stable is not null) {
            document = ReadPackage(stable, maxInputBytes, limits, cancellationToken);
        } else {
            using var snapshotSource = File.OpenRead(fullPath);
            document = LoadSnapshot(snapshotSource, maxInputBytes, limits, cancellationToken);
        }
        document._filePath = fullPath;
        return document;
    });
    /// <summary>Loads from memory with bounded package and XML expansion; a byte array converts implicitly.</summary>
    public static XpsDocument Load(ReadOnlyMemory<byte> bytes, XpsLoadOptions? options = null, CancellationToken cancellationToken = default) {
        using var stream = System.Runtime.InteropServices.MemoryMarshal.TryGetArray(bytes, out ArraySegment<byte> segment)
            ? new MemoryStream(segment.Array!, segment.Offset, segment.Count, false)
            : new MemoryStream(bytes.ToArray(), false);
        return Load(stream, options, cancellationToken);
    }
    /// <summary>Reads from the current position to EOF. The caller's stream remains open; non-seekable streams are supported.</summary>
    public static XpsDocument Load(Stream stream, XpsLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Xps, options?.OnReport, () => {
        ArgumentNullException.ThrowIfNull(stream);
        options ??= new XpsLoadOptions();
        long maxInputBytes = options.SnapshotMaxInputBytes();
        return LoadSnapshot(stream, maxInputBytes, options.SnapshotLimits(), cancellationToken);
    });

    /// <summary>Asynchronously snapshots a bounded file and binds the document to its full path.</summary>
    public static async Task<XpsDocument> LoadAsync(string path, XpsLoadOptions? options = null, CancellationToken cancellationToken = default) {
        string fullPath = Path.GetFullPath(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, useAsync: true);
        var document = await LoadAsync(stream, options, cancellationToken).ConfigureAwait(false);
        document._filePath = fullPath;
        return document;
    }

    /// <summary>Reads asynchronously from the current position to EOF, leaving the caller's stream open.</summary>
    public static Task<XpsDocument> LoadAsync(Stream stream, XpsLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.Xps, options?.OnReport, async () => {
            ArgumentNullException.ThrowIfNull(stream);
            options ??= new XpsLoadOptions();
            long maxInputBytes = options.SnapshotMaxInputBytes();
            var limits = options.SnapshotLimits();
            byte[] bytes;
            try {
                bytes = await OfficeStreamReader.ReadRemainingBytesAsync(stream, cancellationToken, maxInputBytes).ConfigureAwait(false);
            } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
                throw Limit(nameof(XpsLoadOptions.MaxInputBytes), maxInputBytes, null, "XPS input byte limit exceeded.", exception);
            }
            cancellationToken.ThrowIfCancellationRequested();
            using var input = new MemoryStream(bytes, writable: false);
            return ReadPackage(input, maxInputBytes, limits, cancellationToken);
        });

    private static XpsDocument LoadSnapshot(Stream stream, long maxInputBytes, XpsReadLimits limits, CancellationToken cancellationToken) {
        byte[] bytes;
        try {
            // Reads a seekable source into one exact-size array, and a non-seekable one without regrowing a buffer.
            bytes = OfficeStreamReader.ReadRemainingBytes(stream, cancellationToken, maxInputBytes);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw Limit(nameof(XpsLoadOptions.MaxInputBytes), maxInputBytes, null, "XPS input byte limit exceeded.", exception);
        }
        using var input = new MemoryStream(bytes, writable: false);
        return ReadPackage(input, maxInputBytes, limits, cancellationToken);
    }

    internal static OfficeLimitExceededException Limit(string limitName, long limit, long? actual, string message, Exception? innerException = null) =>
        new(OfficeLimitOwners.Xps, limitName, limit, actual, message, innerException);

    private static XpsDocument ReadPackage(Stream input, long maxInputBytes, XpsReadLimits limits, CancellationToken cancellationToken) {
        if (input.Length > maxInputBytes) throw Limit(nameof(XpsLoadOptions.MaxInputBytes), maxInputBytes, input.Length, "XPS input byte limit exceeded.");
        var scan = OfficeArchiveSafety.ScanZipCentralDirectory(input, input.Length, limits.MaxParts, cancellationToken);
        if (scan.IsValid && scan.LimitExceeded) throw Limit(nameof(limits.MaxParts), limits.MaxParts, scan.EntryCount, "Invalid or excessive XPS ZIP directory.");
        if (!scan.IsValid) throw new InvalidDataException("Invalid or excessive XPS ZIP directory.");
        var parts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        using (var zip = new ZipArchive(input, ZipArchiveMode.Read, true)) {
            long expanded = 0;
            foreach (var entry in zip.Entries) {
                cancellationToken.ThrowIfCancellationRequested();
                if (entry.FullName.EndsWith("/", StringComparison.Ordinal)) continue;
                string name = XpsPackage.PartName(entry.FullName);
                if (entry.FullName.StartsWith("/", StringComparison.Ordinal) || parts.ContainsKey(name)) throw new InvalidDataException("Duplicate or absolute XPS ZIP part.");
                if (entry.Length > limits.MaxPartBytes) throw Limit(nameof(limits.MaxPartBytes), limits.MaxPartBytes, entry.Length, "XPS expanded byte limit exceeded.");
                if (entry.Length > limits.MaxExpandedBytes - expanded) throw Limit(nameof(limits.MaxExpandedBytes), limits.MaxExpandedBytes, expanded + entry.Length, "XPS expanded byte limit exceeded.");
                expanded += entry.Length;
                using var part = entry.Open();
                parts.Add(name, OfficeArchiveSafety.ReadEntryBytes(part, entry.Length, limits.MaxPartBytes, cancellationToken));
            }
        }
        parts = OfficeOpcPieceAssembler.Assemble(parts, limits.MaxPartBytes, nameof(limits.MaxPartBytes), cancellationToken);
        byte[] Required(string name) => parts.TryGetValue(name, out var data) ? data : throw new InvalidDataException("Missing XPS part: " + name);
        XElement rels = XpsPackage.Xml(Required("_rels/.rels"), limits, cancellationToken);
        if (rels.Name != XpsPackage.Relationships + "Relationships") throw new InvalidDataException("Invalid package relationships.");
        var starts = rels.Elements(XpsPackage.Relationships + "Relationship").Where(r => (string?)r.Attribute("Type") == XpsPackage.StartRelationship(XpsFormat.Xps) || (string?)r.Attribute("Type") == XpsPackage.StartRelationship(XpsFormat.OpenXps)).ToArray();
        if (starts.Length != 1 || ((string?)starts[0].Attribute("TargetMode") ?? "Internal") != "Internal") throw new InvalidDataException("An XPS package requires one internal fixed-representation relationship.");
        XpsFormat format = (string?)starts[0].Attribute("Type") == XpsPackage.StartRelationship(XpsFormat.Xps) ? XpsFormat.Xps : XpsFormat.OpenXps;
        string sequence = XpsPackage.Resolve("", (string?)starts[0].Attribute("Target") ?? "");
        var result = new XpsDocument(format, limits, sequence);
        foreach (var part in parts) result._parts.Add(part.Key, part.Value);
        result.ReadTypes(cancellationToken);
        result.ReadStructure(cancellationToken);
        return result;
    }
    internal byte[] Part(string name) => _parts.TryGetValue(name, out var bytes) ? bytes : throw new InvalidDataException("Missing XPS part: " + name);
    internal XElement ReadXml(string name, CancellationToken token) => XpsPackage.Xml(Part(name), _limits, token);
    internal string ContentType(string name) => _types.TryGetValue(name, out var type) ? type : throw new InvalidDataException("Missing content type: " + name);
    private XElement RequiredXml(string name, string root, string type, CancellationToken token) {
        if (ContentType(name) != XpsPackage.Type(type)) throw new InvalidDataException("Incorrect XPS content type: " + name);
        XElement xml = ReadXml(name, token);
        if (xml.Name != XName.Get(root, XpsPackage.Namespace(Format))) throw new InvalidDataException("Incorrect XPS root or mixed dialect: " + name);
        return xml;
    }
    private void ReadTypes(CancellationToken token) {
        XElement types = ReadXml("[Content_Types].xml", token);
        if (types.Name != XpsPackage.ContentTypes + "Types") throw new InvalidDataException("Invalid OPC content-types root.");
        var defaults = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var item in types.Elements(XpsPackage.ContentTypes + "Default")) {
            string extension = (string?)item.Attribute("Extension") ?? "";
            if (defaults.ContainsKey(extension)) throw new InvalidDataException("Duplicate default content type.");
            defaults.Add(extension, (string?)item.Attribute("ContentType") ?? "");
        }
        foreach (var name in _parts.Keys) if (defaults.TryGetValue(Path.GetExtension(name).TrimStart('.'), out var type)) _types[name] = type;
        var overrides = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var item in types.Elements(XpsPackage.ContentTypes + "Override")) {
            string name = XpsPackage.PartName((string?)item.Attribute("PartName") ?? "");
            if (!overrides.Add(name)) throw new InvalidDataException("Duplicate content type override.");
            _types[name] = (string?)item.Attribute("ContentType") ?? "";
        }
        foreach (string name in _parts.Keys.Where(n => n != "[Content_Types].xml")) _ = ContentType(name);
    }
    private void PutXml(string name, XElement xml, string type) { _parts[name] = XpsPackage.Serialize(xml); _types[name] = XpsPackage.Type(type); }
}
