using OfficeIMO.Core.Internal;
using OfficeIMO.IWork.Internal;
using OfficeIMO.Internal;
using System.Text;
using System.Xml;

namespace OfficeIMO.IWork;

/// <summary>Bounded, read-only representation of a Pages, Numbers, or Keynote source package.</summary>
public sealed partial class IWorkDocument {
    private readonly IWorkLoadOptions _options;
    private readonly IWorkObjectIndex _index;
    private readonly CancellationToken _cancellationToken;
    private readonly IReadOnlyList<OfficePhysicalFileIdentity> _sourceMemberIdentities;
    private readonly OfficePhysicalFileIdentity? _sourceIdentity;

    private IWorkDocument(IWorkDocumentKind kind, IWorkPackageData package,
        IReadOnlyList<IWorkArchiveRecord> records, IWorkLoadOptions options,
        CancellationToken cancellationToken, IWorkLegacyXmlSource? legacyXml = null) {
        Kind = kind;
        LegacyXml = legacyXml;
        ContainerKind = package.ContainerKind;
        ContainerLengthBytes = package.ContainerLengthBytes;
        Entries = Array.AsReadOnly(package.Entries.ToArray());
        ContainerEntries = Array.AsReadOnly(package.ContainerEntries.ToArray());
        SourceDirectoryPath = package.SourceDirectoryPath;
        _sourceMemberIdentities = package.SourceMemberIdentities;
        _sourceIdentity = package.SourceIdentity;
        Records = Array.AsReadOnly(records.ToArray());
        _options = options;
        _cancellationToken = cancellationToken;
        _index = new IWorkObjectIndex(Records, options, cancellationToken);
        BuildVersions = Array.AsReadOnly(ReadBuildVersions(Entries, cancellationToken, legacyXml != null).ToArray());
        Previews = Array.AsReadOnly(ReadPreviews(Entries, options.MaxDecodedImageBytes,
            cancellationToken).ToArray());
        Diagnostics = Array.AsReadOnly(new[] {
            legacyXml == null
                ? new IWorkDiagnostic(OfficeDiagnosticSeverity.Information, "IWORK_SOURCE_READ",
                    $"Read {records.Count} IWA payload records from {package.Entries.Count} package entries.")
                : new IWorkDiagnostic(OfficeDiagnosticSeverity.Information, "IWORK_LEGACY_XML_SOURCE_READ",
                    "Read an iWork ’09 XML source package.", legacyXml.EntryPath)
        });
    }

    private IWorkDocument(IWorkDocument source, CancellationToken cancellationToken) {
        Kind = source.Kind;
        LegacyXml = source.LegacyXml;
        ContainerKind = source.ContainerKind;
        ContainerLengthBytes = source.ContainerLengthBytes;
        Entries = source.Entries;
        ContainerEntries = source.ContainerEntries;
        SourceDirectoryPath = source.SourceDirectoryPath;
        _sourceMemberIdentities = source._sourceMemberIdentities;
        _sourceIdentity = source._sourceIdentity;
        FilePath = source.FilePath;
        Records = source.Records;
        BuildVersions = source.BuildVersions;
        Previews = source.Previews;
        Diagnostics = source.Diagnostics;
        _options = source._options;
        _cancellationToken = cancellationToken;
        _index = source._index.WithCancellation(cancellationToken);
    }

    // A view sharing the loaded package and parsed-message cache whose token replaces, rather than links to, the token used
    // when this source was opened.
    internal IWorkDocument WithCancellation(CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        return cancellationToken == _cancellationToken ? this : new(this, cancellationToken);
    }

    /// <summary>Gets the source application.</summary>
    public IWorkDocumentKind Kind { get; }
    /// <summary>Gets the physical source layout.</summary>
    public IWorkContainerKind ContainerKind { get; }
    /// <summary>Gets the ZIP byte length, or aggregate physical file bytes captured from a directory bundle before nested expansion.</summary>
    public long ContainerLengthBytes { get; }
    /// <summary>Gets preserved package entries, including resources and metadata.</summary>
    public IReadOnlyList<IWorkPackageEntry> Entries { get; }
    internal IReadOnlyList<IWorkPackageEntry> ContainerEntries { get; }
    internal string? SourceDirectoryPath { get; }
    /// <summary>Gets every preserved IWA payload record, including auxiliary payloads.</summary>
    public IReadOnlyList<IWorkArchiveRecord> Records { get; }
    /// <summary>Gets build-history strings recorded by the producer.</summary>
    public IReadOnlyList<string> BuildVersions { get; }
    /// <summary>Gets embedded raster or PDF previews ordered from most useful to least useful.</summary>
    public IReadOnlyList<IWorkPreviewAsset> Previews { get; }
    /// <summary>Gets package-level diagnostics.</summary>
    public IReadOnlyList<IWorkDiagnostic> Diagnostics { get; }
    /// <summary>Gets the preferred raster asset for a visual fallback.</summary>
    public IWorkPreviewAsset? PreferredRasterPreview => Previews.FirstOrDefault(preview =>
        preview.ContentType == "image/jpeg" || preview.ContentType == "image/png");

    /// <summary>Opens an iWork file or directory bundle.</summary>
    /// <param name="path">A Pages, Numbers or Keynote package.</param>
    /// <param name="options">Load settings, or null for the defaults. <see cref="IWorkLoadOptions.ExpectedKind"/> refuses any other application's document.</param>
    /// <param name="cancellationToken">Cancels the load, and later projections and conversions of this source.</param>
    public static IWorkDocument Load(string path, IWorkLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.IWork, options?.OnReport, () => {
        IWorkLoadOptions resolved = (options ?? new IWorkLoadOptions()).Snapshot();
        IWorkPackageData package = IWorkContainerReader.Read(path, resolved, cancellationToken);
        var document = Create(package, resolved.ExpectedKind ?? KindFromExtension(Path.GetExtension(path)), resolved, resolved.ExpectedKind, cancellationToken);
        document.FilePath = package.SourceDirectoryPath == null ? Path.GetFullPath(path) : null;
        return document;
    }, static document => document.Diagnostics.Select(d => new OfficeDiagnostic(d.Code, d.Severity, d.Message, d.EntryPath, lossKind: d.LossKind)));

    /// <summary>Opens a ZIP-based iWork package from a stream, which stays open.</summary>
    /// <param name="stream">A readable Pages, Numbers or Keynote package.</param>
    /// <param name="options">Load settings, or null for the defaults. <see cref="IWorkLoadOptions.ExpectedKind"/> refuses any other application's document.</param>
    /// <param name="cancellationToken">Cancels the load, and later projections and conversions of this source.</param>
    public static IWorkDocument Load(Stream stream, IWorkLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.IWork, options?.OnReport, () => {
        IWorkLoadOptions resolved = (options ?? new IWorkLoadOptions()).Snapshot();
        IWorkPackageData package = IWorkContainerReader.Read(stream, resolved, cancellationToken);
        return Create(package, resolved.ExpectedKind, resolved, resolved.ExpectedKind, cancellationToken);
    }, static document => document.Diagnostics.Select(d => new OfficeDiagnostic(d.Code, d.Severity, d.Message, d.EntryPath, lossKind: d.LossKind)));

    /// <summary>Opens the bytes of a ZIP-based iWork package.</summary>
    /// <param name="bytes">A Pages, Numbers or Keynote package.</param>
    /// <param name="options">Load settings, or null for the defaults. <see cref="IWorkLoadOptions.ExpectedKind"/> refuses any other application's document.</param>
    /// <param name="cancellationToken">Cancels the load, and later projections and conversions of this source.</param>
    public static IWorkDocument Load(ReadOnlyMemory<byte> bytes, IWorkLoadOptions? options = null, CancellationToken cancellationToken = default) {
        using var stream = System.Runtime.InteropServices.MemoryMarshal.TryGetArray(bytes, out ArraySegment<byte> segment)
            ? new MemoryStream(segment.Array!, segment.Offset, segment.Count, writable: false)
            : new MemoryStream(bytes.ToArray(), writable: false);
        return Load(stream, options, cancellationToken);
    }

    /// <summary>Opens an iWork file or directory bundle on a worker thread.</summary>
    /// <param name="path">A Pages, Numbers or Keynote package.</param>
    /// <param name="options">Load settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load, and later projections and conversions of this source.</param>
    public static Task<IWorkDocument> LoadAsync(string path, IWorkLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Task.Run(() => Load(path, options, cancellationToken), cancellationToken);

    /// <summary>Opens a ZIP-based iWork package from a stream, which stays open, on a worker thread.</summary>
    /// <param name="stream">A readable Pages, Numbers or Keynote package.</param>
    /// <param name="options">Load settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load, and later projections and conversions of this source.</param>
    public static Task<IWorkDocument> LoadAsync(Stream stream, IWorkLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Task.Run(() => Load(stream, options, cancellationToken), cancellationToken);

    internal static IWorkDocument Load(string path, IWorkDocumentKind expectedKind, IWorkLoadOptions? options = null,
        CancellationToken cancellationToken = default) => Load(path, Expect(expectedKind, options), cancellationToken);

    internal static IWorkDocument Load(Stream stream, IWorkDocumentKind expectedKind, IWorkLoadOptions? options = null,
        CancellationToken cancellationToken = default) => Load(stream, Expect(expectedKind, options), cancellationToken);

    internal static IWorkDocument Load(ReadOnlyMemory<byte> bytes, IWorkDocumentKind expectedKind, IWorkLoadOptions? options = null,
        CancellationToken cancellationToken = default) => Load(bytes, Expect(expectedKind, options), cancellationToken);

    private static IWorkLoadOptions Expect(IWorkDocumentKind kind, IWorkLoadOptions? options) {
        IWorkLoadOptions expecting = options?.Clone() ?? new IWorkLoadOptions();
        expecting.ExpectedKind = kind;
        return expecting;
    }

    internal IWorkLegacyXmlSource? LegacyXml { get; }
    internal IWorkObjectIndex Index => _index;
    internal IWorkLoadOptions Options => _options;
    internal CancellationToken CancellationToken => _cancellationToken;

    internal IWorkConversionReport CreateReport(IWorkProjectionKind projectionKind,
        IReadOnlyList<IWorkDiagnostic> projectionDiagnostics,
        IWorkPreviewAsset? preview, int reconstructedItemCount,
        IEnumerable<IWorkObjectIdentity?>? reconstructedUnits = null,
        IEnumerable<IWorkObjectIdentity?>? omittedUnits = null,
        IEnumerable<IWorkTable>? tables = null,
        IReadOnlyList<IWorkSourceReferenceIssue>? sourceReferenceIssues = null,
        IReadOnlyList<IWorkSourceDeclarationIssue>? sourceDeclarationIssues = null, bool omitCellComments = false) {
        if (projectionKind is not (IWorkProjectionKind.EditableReconstruction
                or IWorkProjectionKind.VisualFallback)) {
            throw new ArgumentOutOfRangeException(nameof(projectionKind),
                "The projection kind is not defined.");
        }
        IWorkArchiveRecord[] allPreserved = Records.ToArray();
        IReadOnlyList<IWorkArchiveRecord> preserved = _options.PreserveSourceRecords
            ? allPreserved
            : Array.Empty<IWorkArchiveRecord>();
        var cells = new IWorkCellInventory(this, tables, omitCellComments);
        return new IWorkConversionReport(
            Kind,
            projectionKind,
            BuildVersions,
            preserved,
            Diagnostics.Concat(projectionDiagnostics).ToArray(),
            preview,
            Records.Count,
            allPreserved.Length,
            reconstructedItemCount,
            IWorkSourceUnitInventory.Create(this, projectionKind, reconstructedUnits, omittedUnits),
            cells.FormulaCells, sourceReferenceIssues, sourceDeclarationIssues, cells.SourceCellIssues, cells.CellFidelityIssues);
    }

    private static IWorkDocument Create(IWorkPackageData package, IWorkDocumentKind? hint,
        IWorkLoadOptions options, IWorkDocumentKind? expectedKind,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!package.Entries.Any(entry => IWorkArchiveParser.IsIndexArchivePath(entry.Path))) {
            IWorkPackageEntry[] legacyIndexes = package.Entries
                .Where(entry => IWorkLegacyXmlSource.IsIndexPath(entry.Path)).ToArray();
            if (legacyIndexes.Length == 0)
                throw new InvalidDataException(
                    "The package does not contain modern iWork IWA archives or a supported iWork '09 XML index.");
            if (legacyIndexes.Length != 1)
                throw new InvalidDataException("The iWork package declares conflicting legacy indexes.");
            IWorkLegacyXmlSource legacy = IWorkLegacyXmlSource.Read(legacyIndexes[0], options, cancellationToken);
            if (expectedKind.HasValue && expectedKind.Value != legacy.Kind)
                throw new InvalidDataException($"The package is {legacy.Kind}, not the expected {expectedKind.Value} source.");
            return new IWorkDocument(legacy.Kind, package, Array.Empty<IWorkArchiveRecord>(), options,
                cancellationToken, legacy);
        }

        IReadOnlyList<IWorkArchiveRecord> records = IWorkArchiveParser.Parse(package.Entries, options,
            cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        IWorkDocumentKind detected = DetectKind(records, hint, options, cancellationToken);
        if (expectedKind.HasValue && expectedKind.Value != detected) {
            throw new InvalidDataException($"The package is {detected}, not the expected {expectedKind.Value} source.");
        }
        return new IWorkDocument(detected, package, records, options, cancellationToken);
    }

    private static IWorkDocumentKind DetectKind(IReadOnlyList<IWorkArchiveRecord> records,
        IWorkDocumentKind? hint, IWorkLoadOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        bool hasPagesRoot = records.Any(record => record.IsPrimary && record.MessageType == 10000);
        var index = new IWorkObjectIndex(records, options, cancellationToken);
        bool hasNumbersRoot = HasNumbersRoot(index, records, options);
        bool hasKeynoteRoot = HasKeynoteRoot(index, records);
        int rootCount = (hasPagesRoot ? 1 : 0) + (hasNumbersRoot ? 1 : 0) + (hasKeynoteRoot ? 1 : 0);
        if (rootCount > 1) {
            throw new InvalidDataException("The iWork package declares conflicting application roots.");
        }
        if (hasPagesRoot) return IWorkDocumentKind.Pages;
        if (hasNumbersRoot) return IWorkDocumentKind.Numbers;
        if (hasKeynoteRoot) return IWorkDocumentKind.Keynote;
        if (hint.HasValue) return hint.Value;
        throw new InvalidDataException("The iWork application kind could not be identified from the package structure.");
    }

    private static bool HasNumbersRoot(IWorkObjectIndex index,
        IReadOnlyList<IWorkArchiveRecord> records, IWorkLoadOptions options) {
        foreach (IWorkArchiveRecord document in records.Where(record =>
                     record.IsPrimary && record.MessageType == 1)) {
            int declaredSheetCount;
            try {
                declaredSheetCount = IWorkProtobuf.CountFields(document.Payload, 1,
                    options.MaxProtobufFieldCount);
            } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
                continue;
            }
            if (declaredSheetCount > options.MaxProjectedSheets) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxProjectedSheets", options.MaxProjectedSheets,
                    message: $"Numbers sheet count exceeds the configured projection limit of {options.MaxProjectedSheets}.");
            }
            IWorkWireMessage message;
            try {
                message = index.Message(document);
            } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
                continue;
            }
            if (message.HasUnexpectedWireKind(1, IWorkWireKind.Bytes)) continue;
            IReadOnlyList<IWorkArchiveRecord> sheets = index.DereferenceAll(
                message, 1, out int unresolved);
            if (unresolved == 0 && sheets.Count > 0
                && sheets.All(sheet => sheet.MessageType == 2)) return true;
        }
        return false;
    }

    private static bool HasKeynoteRoot(IWorkObjectIndex index,
        IReadOnlyList<IWorkArchiveRecord> records) {
        foreach (IWorkArchiveRecord document in records.Where(record =>
                     record.IsPrimary && record.MessageType == 1)) {
            IWorkWireMessage documentMessage;
            try {
                documentMessage = index.Message(document);
            } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
                continue;
            }
            if (documentMessage.FieldCount(2) != 1
                || documentMessage.HasUnexpectedWireKind(2, IWorkWireKind.Bytes)) continue;
            IWorkArchiveRecord? show = index.Dereference(documentMessage, 2);
            if (show == null || show.MessageType != 2) continue;
            try {
                IWorkWireMessage showMessage = index.Message(show);
                if (showMessage.HasBytes(3)
                    && !showMessage.HasUnexpectedWireKind(3, IWorkWireKind.Bytes)) return true;
            } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
                // A malformed show is not an authoritative Keynote root.
            }
        }
        return false;
    }

    private static IWorkDocumentKind? KindFromExtension(string extension) => extension.ToLowerInvariant() switch {
        ".pages" => IWorkDocumentKind.Pages,
        ".numbers" => IWorkDocumentKind.Numbers,
        ".key" => IWorkDocumentKind.Keynote,
        _ => null
    };

    private static IReadOnlyList<string> ReadBuildVersions(IReadOnlyList<IWorkPackageEntry> entries,
        CancellationToken cancellationToken, bool legacyXml) {
        IWorkPackageEntry? entry = null;
        string path = legacyXml ? "buildVersionHistory.plist" : "Metadata/BuildVersionHistory.plist";
        foreach (IWorkPackageEntry candidate in entries) {
            cancellationToken.ThrowIfCancellationRequested();
            if (string.Equals(candidate.Path, path, StringComparison.OrdinalIgnoreCase)) {
                entry = candidate;
                break;
            }
        }
        if (entry == null) return Array.Empty<string>();
        try {
            using var stream = new MemoryStream(entry.Bytes, writable: false);
            var settings = new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Ignore,
                XmlResolver = null,
                MaxCharactersInDocument = entry.Length,
                MaxCharactersFromEntities = 0
            };
            using XmlReader reader = XmlReader.Create(stream, settings);
            int nodeCount = 0;
            int maximumNodes = checked((int)Math.Min(100_000L, Math.Max(16L, entry.Length)));
            long maximumCharacters = Math.Min(16L * 1024 * 1024, entry.Length);
            long extractedCharacters = 0;
            bool sawPlist = false;
            bool sawArray = false;
            var values = new List<string>();
            while (ReadBuildHistoryNode(reader, ref nodeCount, maximumNodes, cancellationToken)) {
                if (reader.Depth > 8) return Array.Empty<string>();
                if (reader.NodeType != XmlNodeType.Element) continue;
                if (reader.Depth == 0 && reader.LocalName == "plist" && reader.NamespaceURI.Length == 0
                    && !sawPlist) {
                    sawPlist = true;
                    continue;
                }
                if (reader.Depth == 1 && reader.LocalName == "array" && reader.NamespaceURI.Length == 0
                    && sawPlist && !sawArray) {
                    sawArray = true;
                    continue;
                }
                if (reader.Depth != 2 || reader.LocalName != "string" || reader.NamespaceURI.Length != 0
                    || !sawArray
                    || !TryReadBuildHistoryString(reader, ref nodeCount, maximumNodes,
                        ref extractedCharacters, maximumCharacters, cancellationToken,
                        out string value)) {
                    return Array.Empty<string>();
                }
                if (!string.IsNullOrWhiteSpace(value)) values.Add(value);
            }
            cancellationToken.ThrowIfCancellationRequested();
            return sawPlist && sawArray ? values : Array.Empty<string>();
        } catch (Exception exception) when (exception is XmlException or InvalidOperationException
                or InvalidDataException or IOException) {
            return Array.Empty<string>();
        }
    }

    private static bool ReadBuildHistoryNode(XmlReader reader, ref int nodeCount,
        int maximumNodes, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!reader.Read()) return false;
        if (nodeCount >= maximumNodes) throw new InvalidDataException("Build history XML exceeds the node limit.");
        nodeCount++;
        return true;
    }

    private static bool TryReadBuildHistoryString(XmlReader reader, ref int nodeCount,
        int maximumNodes, ref long extractedCharacters, long maximumCharacters,
        CancellationToken cancellationToken,
        out string value) {
        value = string.Empty;
        if (reader.IsEmptyElement) return true;
        var builder = new StringBuilder();
        var buffer = new char[1024];
        while (ReadBuildHistoryNode(reader, ref nodeCount, maximumNodes, cancellationToken)) {
            if (reader.Depth > 8) return false;
            if (reader.NodeType == XmlNodeType.EndElement) {
                if (reader.Depth != 2 || reader.LocalName != "string" || reader.NamespaceURI.Length != 0) {
                    return false;
                }
                value = builder.ToString();
                return true;
            }
            if (reader.NodeType is not (XmlNodeType.Text or XmlNodeType.CDATA
                    or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace)) {
                return false;
            }
            int read;
            while ((read = reader.ReadValueChunk(buffer, 0, buffer.Length)) > 0) {
                cancellationToken.ThrowIfCancellationRequested();
                if (extractedCharacters > maximumCharacters - read) return false;
                extractedCharacters += read;
                builder.Append(buffer, 0, read);
            }
        }
        return false;
    }

    private static IReadOnlyList<IWorkPreviewAsset> ReadPreviews(
        IReadOnlyList<IWorkPackageEntry> entries, long maximumDecodedBytes,
        CancellationToken cancellationToken) {
        var previews = new List<IWorkPreviewAsset>();
        var recognizedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        long remainingDecodedBytes = maximumDecodedBytes;
        var matches = new List<IWorkPackageEntry>();
        foreach (IWorkPackageEntry entry in entries) {
            cancellationToken.ThrowIfCancellationRequested();
            if (PreviewMediaType(entry.Path) != null
                && IsKnownPreviewPath(entry.Path.ToLowerInvariant())) matches.Add(entry);
        }
        IEnumerable<IWorkPackageEntry> candidates = matches
            .OrderBy(entry => PreviewMediaType(entry.Path) == "application/pdf" ? 0 : 1)
            .ThenBy(entry => PreviewRank(entry.Path))
            .ThenByDescending(entry => entry.Bytes.LongLength)
            .ThenBy(entry => entry.Path, StringComparer.OrdinalIgnoreCase)
            .ThenBy(entry => entry.Path, StringComparer.Ordinal);
        foreach (IWorkPackageEntry entry in candidates) {
            cancellationToken.ThrowIfCancellationRequested();
            string mediaType = PreviewMediaType(entry.Path)!;
            if (recognizedPaths.Contains(entry.Path)
                || !HasExpectedSignature(entry.Bytes, mediaType, cancellationToken)) continue;
            IWorkVisualCoverage coverage = mediaType == "application/pdf"
                ? IWorkVisualCoverage.Unknown
                : IWorkVisualCoverage.FirstPageOrCompositePreview;
            (int? width, int? height) = IWorkImageInfo.Read(
                entry.Bytes, mediaType, remainingDecodedBytes, out long decodedBytes,
                cancellationToken);
            if (decodedBytes < 0 || decodedBytes > remainingDecodedBytes) continue;
            remainingDecodedBytes -= decodedBytes;
            if (mediaType != "application/pdf" && (!width.HasValue || !height.HasValue)) continue;
            recognizedPaths.Add(entry.Path);
            previews.Add(new IWorkPreviewAsset(entry.Path, mediaType, coverage, width, height, entry.Bytes));
        }
        cancellationToken.ThrowIfCancellationRequested();
        return previews
            .OrderBy(preview => preview.ContentType == "application/pdf" ? 0 : 1)
            .ThenBy(preview => PreviewRank(preview.Path))
            .ThenByDescending(preview => preview.Length)
            .ToArray();
    }

    private static int PreviewRank(string path) {
        string lower = path.ToLowerInvariant();
        if (lower.EndsWith("preview.jpg", StringComparison.Ordinal)
            || lower.EndsWith("preview.jpeg", StringComparison.Ordinal)
            || lower.EndsWith("preview.png", StringComparison.Ordinal)) return 0;
        if (lower.Contains("preview-web")) return 1;
        if (lower.Contains("preview-micro")) return 3;
        return 2;
    }

    private static string? PreviewMediaType(string path) {
        string lower = path.ToLowerInvariant();
        if (lower.EndsWith(".jpg", StringComparison.Ordinal)
            || lower.EndsWith(".jpeg", StringComparison.Ordinal)) return "image/jpeg";
        if (lower.EndsWith(".png", StringComparison.Ordinal)) return "image/png";
        return lower.EndsWith(".pdf", StringComparison.Ordinal) ? "application/pdf" : null;
    }

    private static bool IsKnownPreviewPath(string lowerPath) {
        if (lowerPath.IndexOf('/') < 0) {
            return lowerPath is "preview.jpg" or "preview.jpeg" or "preview.png" or "preview.pdf"
                or "preview-web.jpg" or "preview-web.jpeg" or "preview-web.png"
                or "preview-micro.jpg" or "preview-micro.jpeg" or "preview-micro.png";
        }
        return lowerPath is "quicklook/preview.pdf" or "quicklook/preview.jpg" or "quicklook/preview.jpeg"
            or "quicklook/preview.png" or "quicklook/thumbnail.jpg" or "quicklook/thumbnail.jpeg"
            or "quicklook/thumbnail.png";
    }

    private static bool HasExpectedSignature(byte[] bytes, string mediaType,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (mediaType == "image/jpeg") return bytes.Length >= 3 && bytes[0] == 0xff && bytes[1] == 0xd8 && bytes[2] == 0xff;
        if (mediaType == "image/png") {
            byte[] signature = { 0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a };
            return bytes.Length >= signature.Length && signature.Where((value, index) => bytes[index] != value).Any() == false;
        }
        if (mediaType != "application/pdf") return false;
        bool complete = IWorkPdfInfo.IsComplete(bytes, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return complete;
    }
}
