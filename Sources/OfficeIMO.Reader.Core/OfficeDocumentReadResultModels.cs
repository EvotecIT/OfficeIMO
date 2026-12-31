using OfficeIMO.Drawing;
using System.Text.Json.Serialization;

namespace OfficeIMO.Reader;

// Stable schema values for the OfficeIMO document read result transport contract.
public static partial class OfficeDocumentReadResultSchema {
    /// <summary>
    /// Stable schema identifier for shared document readback results.
    /// </summary>
    public const string Id = "officeimo.document.read-result";

}

/// <summary>
/// Shared result envelope for document readback workflows.
/// </summary>
public sealed class OfficeDocumentReadResult {
    /// <summary>
    /// Reads a result written by <see cref="OfficeDocumentReadResultJson.ToJson(OfficeDocumentReadResult, bool)"/>.
    /// </summary>
    /// <param name="json">UTF-16 JSON text containing one complete result envelope.</param>
    /// <exception cref="System.Text.Json.JsonException">The payload is not valid JSON or cannot be mapped to the transport model.</exception>
    /// <exception cref="OfficeDocumentReadResultSchemaException">The schema identifier or version is not supported.</exception>
    public static OfficeDocumentReadResult Parse(string json) => OfficeDocumentReadResultJson.Deserialize(json);

    /// <summary>
    /// Result schema identifier.
    /// </summary>
    public string SchemaId { get; set; } = OfficeDocumentReadResultSchema.Id;

    /// <summary>
    /// Result schema version.
    /// </summary>
    public int SchemaVersion { get; set; } = OfficeDocumentReadResultSchema.CurrentVersion;

    /// <summary>
    /// Source input kind that produced this result.
    /// </summary>
    public ReaderInputKind Kind { get; set; } = ReaderInputKind.Unknown;

    /// <summary>
    /// Source document metadata used for citations and incremental processing.
    /// </summary>
    public OfficeDocumentSource Source { get; set; } = new OfficeDocumentSource();

    /// <summary>
    /// Capability identifiers used while producing this result.
    /// </summary>
    public IReadOnlyList<string> CapabilitiesUsed { get; set; } = Array.Empty<string>();

    /// <summary>
    /// Portable Markdown representation when available.
    /// </summary>
    public string? Markdown { get; set; }

    /// <summary>
    /// Portable or review HTML representation when available.
    /// </summary>
    public string? Html { get; set; }

    /// <summary>
    /// Deterministic JSON representation when a producer emits one.
    /// </summary>
    public string? Json { get; set; }

    /// <summary>
    /// Reader chunks produced by the same extraction run.
    /// </summary>
    public IReadOnlyList<ReaderChunk> Chunks { get; set; } = Array.Empty<ReaderChunk>();


    /// <summary>
    /// Document-level metadata entries discovered during reading.
    /// </summary>
    public IReadOnlyList<OfficeDocumentMetadataEntry> Metadata { get; set; } = Array.Empty<OfficeDocumentMetadataEntry>();

    /// <summary>
    /// Page, slide, sheet, or diagram-page records produced by document reading.
    /// </summary>
    public IReadOnlyList<OfficeDocumentPage> Pages { get; set; } = Array.Empty<OfficeDocumentPage>();

    /// <summary>
    /// Normalized logical blocks in source order.
    /// </summary>
    public IReadOnlyList<OfficeDocumentBlock> Blocks { get; set; } = Array.Empty<OfficeDocumentBlock>();

    /// <summary>
    /// Structured tables extracted or detected during reading.
    /// </summary>
    public IReadOnlyList<ReaderTable> Tables { get; set; } = Array.Empty<ReaderTable>();

    /// <summary>
    /// Images, previews, and other binary or visual assets discovered during reading.
    /// </summary>
    public IReadOnlyList<OfficeDocumentAsset> Assets { get; set; } = Array.Empty<OfficeDocumentAsset>();

    /// <summary>
    /// Hyperlinks, internal destinations, and navigation targets discovered during reading.
    /// </summary>
    public IReadOnlyList<OfficeDocumentLink> Links { get; set; } = Array.Empty<OfficeDocumentLink>();

    /// <summary>
    /// Form fields or widgets discovered during reading.
    /// </summary>
    public IReadOnlyList<OfficeDocumentFormField> Forms { get; set; } = Array.Empty<OfficeDocumentFormField>();

    /// <summary>
    /// Regions that likely need OCR before text extraction can be considered complete.
    /// </summary>
    public IReadOnlyList<OfficeDocumentOcrCandidate> OcrCandidates { get; set; } = Array.Empty<OfficeDocumentOcrCandidate>();

    /// <summary>
    /// Structured visual payloads discovered during reading.
    /// </summary>
    public IReadOnlyList<ReaderVisual> Visuals { get; set; } = Array.Empty<ReaderVisual>();

    /// <summary>
    /// Warnings and diagnostics emitted during reading.
    /// </summary>
    public IReadOnlyList<OfficeDocumentDiagnostic> Diagnostics { get; set; } = Array.Empty<OfficeDocumentDiagnostic>();
    /// <summary>Complete rich results for nested documents, scoped by their container-relative or virtual path.</summary>
    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull)]
    public IReadOnlyList<OfficeDocumentNestedResult> NestedDocuments { get; set; } = Array.Empty<OfficeDocumentNestedResult>();

}

/// <summary>
/// Normalized document-level metadata entry emitted by a document read adapter.
/// </summary>
public sealed class OfficeDocumentMetadataEntry {
    /// <summary>
    /// Stable metadata identifier within the read result.
    /// </summary>
    public string Id { get; set; } = string.Empty;

    /// <summary>
    /// Producer-normalized metadata category, such as core, catalog, outline, or destination.
    /// </summary>
    public string Category { get; set; } = string.Empty;

    /// <summary>
    /// Metadata entry name.
    /// </summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>
    /// Metadata entry value when it can be represented as stable text.
    /// </summary>
    public string? Value { get; set; }

    /// <summary>
    /// Producer-normalized value kind, such as string, number, boolean, count, or object.
    /// </summary>
    public string? ValueType { get; set; }

    /// <summary>
    /// Source-specific object, relationship, or resource identifier.
    /// </summary>
    public string? SourceObjectId { get; set; }

    /// <summary>
    /// Source location for metadata that targets a document region or page.
    /// </summary>
    public ReaderLocation? Location { get; set; }

    /// <summary>
    /// Additional stable scalar attributes for metadata that needs more than one value.
    /// </summary>
    public IReadOnlyDictionary<string, string> Attributes { get; set; } = new Dictionary<string, string>(StringComparer.Ordinal);
}

/// <summary>
/// Source metadata shared by document read results.
/// </summary>
public sealed class OfficeDocumentSource {
    /// <summary>
    /// Source path or logical source name.
    /// </summary>
    public string? Path { get; set; }

    /// <summary>
    /// Stable source identifier when available.
    /// </summary>
    public string? SourceId { get; set; }

    /// <summary>
    /// Source content hash when available.
    /// </summary>
    public string? SourceHash { get; set; }

    /// <summary>
    /// Source last-write timestamp in UTC when available.
    /// </summary>
    public DateTime? LastWriteUtc { get; set; }

    /// <summary>
    /// Source length in bytes when available.
    /// </summary>
    [System.Text.Json.Serialization.JsonPropertyName("lengthBytes")]
    public long? Length { get; set; }

    /// <summary>
    /// Source title metadata when available.
    /// </summary>
    public string? Title { get; set; }

    /// <summary>
    /// Source author metadata when available.
    /// </summary>
    public string? Author { get; set; }

    /// <summary>
    /// Source subject metadata when available.
    /// </summary>
    public string? Subject { get; set; }

    /// <summary>
    /// Source keyword metadata when available.
    /// </summary>
    public string? Keywords { get; set; }
}

/// <summary>
/// Page-like container in a shared read result.
/// </summary>
public sealed class OfficeDocumentPage {
    /// <summary>
    /// Gets a new location built from this container's number, kind and name without treating sheet or slide ordinals as pages.
    /// </summary>
    public ReaderLocation ResolvedLocation => OfficeDocumentModelTraversal.BuildPageLocation(this);

    /// <summary>
    /// One-based page, slide, sheet, or diagram-page number when applicable.
    /// </summary>
    public int? Number { get; set; }

    /// <summary>
    /// Producer-specific page name or label when available.
    /// </summary>
    public string? Name { get; set; }

    /// <summary>
    /// Page width in points when available.
    /// </summary>
    public double? Width { get; set; }

    /// <summary>
    /// Page height in points when available.
    /// </summary>
    public double? Height { get; set; }

    /// <summary>
    /// Rotation in degrees when available.
    /// </summary>
    public int? RotationDegrees { get; set; }

    /// <summary>
    /// Location metadata for the page-like container.
    /// </summary>
    public ReaderLocation Location {
        // Created on first read: producers almost always assign their own location.
        get => _location ??= new ReaderLocation();
        set => _location = value;
    }
    private ReaderLocation? _location;

    /// <summary>
    /// Logical blocks on this page-like container.
    /// </summary>
    public IReadOnlyList<OfficeDocumentBlock> Blocks { get; set; } = Array.Empty<OfficeDocumentBlock>();

    /// <summary>
    /// Structured tables associated with this page-like container.
    /// </summary>
    public IReadOnlyList<ReaderTable> Tables { get; set; } = Array.Empty<ReaderTable>();

    /// <summary>
    /// Assets associated with this page-like container.
    /// </summary>
    public IReadOnlyList<OfficeDocumentAsset> Assets { get; set; } = Array.Empty<OfficeDocumentAsset>();

    /// <summary>
    /// Links associated with this page-like container.
    /// </summary>
    public IReadOnlyList<OfficeDocumentLink> Links { get; set; } = Array.Empty<OfficeDocumentLink>();

    /// <summary>
    /// Form fields or widgets associated with this page-like container.
    /// </summary>
    public IReadOnlyList<OfficeDocumentFormField> Forms { get; set; } = Array.Empty<OfficeDocumentFormField>();

    /// <summary>
    /// OCR candidate regions associated with this page-like container.
    /// </summary>
    public IReadOnlyList<OfficeDocumentOcrCandidate> OcrCandidates { get; set; } = Array.Empty<OfficeDocumentOcrCandidate>();
}

/// <summary>
/// Normalized logical block emitted by a document read adapter.
/// </summary>
public sealed class OfficeDocumentBlock {
    // A bounded chunk can be promoted into the canonical block/page model without
    // losing its continuation or structured-table projection provenance.
    internal ReaderChunk? ChunkProjection { get; set; }

    /// <summary>Recognition provenance for OCR text; null means no recognition provenance was supplied.</summary>
    public OfficeDocumentRecognitionEvidence? Recognition { get; set; }

    /// <summary>
    /// Stable block identifier within the read result.
    /// </summary>
    public string Id { get; set; } = string.Empty;

    /// <summary>
    /// Producer-normalized block kind, such as heading, paragraph, table, or list-item.
    /// </summary>
    public string Kind { get; set; } = string.Empty;

    /// <summary>
    /// Text content for text-like blocks.
    /// </summary>
    public string Text { get; set; } = string.Empty;

    /// <summary>
    /// Optional block level, such as heading level or list nesting depth.
    /// </summary>
    public int? Level { get; set; }

    /// <summary>
    /// Optional marker for list or leader blocks.
    /// </summary>
    public string? Marker { get; set; }

    /// <summary>
    /// Resolved numeric index of an ordered list item, independent of its displayed marker.
    /// Null means an unordered item or an adapter that did not supply an index.
    /// </summary>
    public int? ListIndex { get; set; }

    /// <summary>
    /// Identity of the list a list item belongs to: the same for every item of one list and different for adjacent
    /// lists. A nested list has its own identity. Null means the adapter cannot tell lists apart, so consumers group
    /// consecutive list items by level only.
    /// </summary>
    public string? ListId { get; set; }

    /// <summary>
    /// Source location for this block.
    /// </summary>
    public ReaderLocation Location {
        // Created on first read: producers almost always assign their own location.
        get => _location ??= new ReaderLocation();
        set => _location = value;
    }
    private ReaderLocation? _location;

    /// <summary>
    /// Source geometry in points when available.
    /// </summary>
    public OfficeDocumentRegion? Region { get; set; }
}

/// <summary>
/// Rectangular source region in document coordinate units.
/// </summary>
public sealed class OfficeDocumentRegion {
    /// <summary>Left X coordinate.</summary>
    public double X { get; set; }

    /// <summary>Bottom or top Y coordinate, depending on the source coordinate system.</summary>
    public double Y { get; set; }

    /// <summary>Region width.</summary>
    public double Width { get; set; }

    /// <summary>Region height.</summary>
    public double Height { get; set; }
}

/// <summary>
/// Asset metadata emitted by a document read adapter.
/// </summary>
public sealed class OfficeDocumentAsset {
    /// <summary>
    /// Checks whether <see cref="PayloadBytes"/> match <see cref="PayloadHash"/>.
    /// </summary>
    /// <param name="actualHash">Computed SHA-256 hash when validation could run.</param>
    /// <returns><see langword="false"/> when there is no payload or hash to compare.</returns>
    public bool PayloadHashMatches(out string? actualHash) {
        byte[]? payload = PayloadBytes;
        if (payload == null || payload.Length == 0 || string.IsNullOrWhiteSpace(PayloadHash)) {
            actualHash = null;
            return false;
        }

        actualHash = OfficeDocumentAssetHash.ComputeSha256Hex(payload);
        return string.Equals(PayloadHash!.Trim(), actualHash, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Stable asset identifier within the read result.
    /// </summary>
    public string Id { get; set; } = string.Empty;

    /// <summary>
    /// Normalized asset kind, such as image or preview.
    /// </summary>
    public string Kind { get; set; } = string.Empty;

    /// <summary>
    /// Media type when known.
    /// </summary>
    public string? MediaType { get; set; }

    /// <summary>
    /// Suggested file extension when known.
    /// </summary>
    public string? Extension { get; set; }

    /// <summary>
    /// Deterministic suggested filename for writing this asset outside the read result envelope.
    /// </summary>
    public string? FileName { get; set; }

    /// <summary>
    /// Accessibility description or alternate text when available from the source document.
    /// </summary>
    public string? AltText { get; set; }

    /// <summary>
    /// Source title or caption-like label when available from the asset metadata.
    /// </summary>
    public string? Title { get; set; }

    /// <summary>
    /// Width in pixels or source units when known.
    /// </summary>
    public int? Width { get; set; }

    /// <summary>
    /// Height in pixels or source units when known.
    /// </summary>
    public int? Height { get; set; }

    /// <summary>
    /// What the document hides at the edges of the image. The payload stays the whole image, but its text is recognized
    /// only in the visible part.
    /// </summary>
    internal OfficeImageSourceCrop Crop { get; set; }

    /// <summary>The crop in JSON, which leaves out the binary image but lets a reader of it restore the image and its visible part.</summary>
    [JsonInclude]
    [JsonPropertyName("crop")]
    internal OfficeDocumentAssetCrop? TransportCrop {
        get => Crop.HasCrop ? new OfficeDocumentAssetCrop { Left = Crop.Left, Top = Crop.Top, Right = Crop.Right, Bottom = Crop.Bottom } : null;
        set => Crop = value == null ? default : OfficeImageSourceCrop.FromClampedFractions(value.Left, value.Top, value.Right, value.Bottom);
    }

    /// <summary>
    /// Whether the orientation that a camera recorded tells how the photo is seen. A page or slide places its pictures itself.
    /// </summary>
    [JsonInclude]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    internal bool UsesRecordedOrientation { get; set; }

    /// <summary>
    /// Asset byte length when known.
    /// </summary>
    [System.Text.Json.Serialization.JsonPropertyName("lengthBytes")]
    public long? Length { get; set; }

    /// <summary>
    /// Stable payload hash when available.
    /// </summary>
    public string? PayloadHash { get; set; }

    /// <summary>
    /// Optional in-memory payload for callers that request materializable assets. This payload is not included in JSON transport output.
    /// </summary>
    [JsonIgnore]
    public byte[]? PayloadBytes { get; set; }

    /// <summary>
    /// Source-specific relationship, resource, or object identifier.
    /// </summary>
    public string? SourceObjectId { get; set; }

    /// <summary>
    /// Source geometry for this asset when the read adapter can locate a concrete placement.
    /// </summary>
    public OfficeDocumentRegion? Region { get; set; }

    /// <summary>
    /// Source location for this asset.
    /// </summary>
    public ReaderLocation Location {
        // Created on first read: producers almost always assign their own location.
        get => _location ??= new ReaderLocation();
        set => _location = value;
    }
    private ReaderLocation? _location;
}

/// <summary>
/// Hyperlink or navigation target emitted by a document read adapter.
/// </summary>
public sealed class OfficeDocumentLink {
    /// <summary>
    /// Stable link identifier within the read result.
    /// </summary>
    public string Id { get; set; } = string.Empty;

    /// <summary>
    /// Normalized link kind, such as uri, destination, named-action, or remote.
    /// </summary>
    public string Kind { get; set; } = string.Empty;

    /// <summary>
    /// URI target when available.
    /// </summary>
    public string? Uri { get; set; }

    /// <summary>
    /// Internal destination name when available.
    /// </summary>
    public string? DestinationName { get; set; }

    /// <summary>
    /// Internal destination page number when available.
    /// </summary>
    public int? DestinationPageNumber { get; set; }

    /// <summary>
    /// Internal destination mode when available.
    /// </summary>
    public string? DestinationMode { get; set; }

    /// <summary>
    /// Internal destination top coordinate when available.
    /// </summary>
    public double? DestinationTop { get; set; }

    /// <summary>
    /// Internal destination left coordinate when available.
    /// </summary>
    public double? DestinationLeft { get; set; }

    /// <summary>
    /// Internal destination bottom coordinate when available.
    /// </summary>
    public double? DestinationBottom { get; set; }

    /// <summary>
    /// Internal destination right coordinate when available.
    /// </summary>
    public double? DestinationRight { get; set; }

    /// <summary>
    /// Viewer named action when available.
    /// </summary>
    public string? NamedAction { get; set; }

    /// <summary>
    /// Remote file target when available.
    /// </summary>
    public string? RemoteFile { get; set; }

    /// <summary>
    /// Remote destination name within the remote file when available.
    /// </summary>
    public string? RemoteDestinationName { get; set; }

    /// <summary>
    /// Remote destination page number within the remote file when available.
    /// </summary>
    public int? RemoteDestinationPageNumber { get; set; }

    /// <summary>
    /// Remote destination mode when available.
    /// </summary>
    public string? RemoteDestinationMode { get; set; }

    /// <summary>
    /// Remote destination top coordinate when available.
    /// </summary>
    public double? RemoteDestinationTop { get; set; }

    /// <summary>
    /// Remote destination left coordinate when available.
    /// </summary>
    public double? RemoteDestinationLeft { get; set; }

    /// <summary>
    /// Remote destination bottom coordinate when available.
    /// </summary>
    public double? RemoteDestinationBottom { get; set; }

    /// <summary>
    /// Remote destination right coordinate when available.
    /// </summary>
    public double? RemoteDestinationRight { get; set; }

    /// <summary>
    /// Optional display or annotation text for the link.
    /// </summary>
    public string? Text { get; set; }

    /// <summary>
    /// Source location for this link.
    /// </summary>
    public ReaderLocation Location {
        // Created on first read: producers almost always assign their own location.
        get => _location ??= new ReaderLocation();
        set => _location = value;
    }
    private ReaderLocation? _location;

    /// <summary>
    /// Source geometry in points when available.
    /// </summary>
    public OfficeDocumentRegion? Region { get; set; }
}

/// <summary>
/// Form field or widget emitted by a document read adapter.
/// </summary>
public sealed class OfficeDocumentFormField {
    /// <summary>
    /// Stable form-field identifier within the read result.
    /// </summary>
    public string Id { get; set; } = string.Empty;

    /// <summary>
    /// Field name when available.
    /// </summary>
    public string? Name { get; set; }

    /// <summary>
    /// Normalized or source-specific field kind.
    /// </summary>
    public string Kind { get; set; } = string.Empty;

    /// <summary>
    /// Current field value when available.
    /// </summary>
    public string? Value { get; set; }

    /// <summary>
    /// True when the source marks the field read-only.
    /// </summary>
    public bool IsReadOnly { get; set; }

    /// <summary>
    /// True when the source marks the field required.
    /// </summary>
    public bool IsRequired { get; set; }

    /// <summary>
    /// Source location for this field or widget.
    /// </summary>
    public ReaderLocation Location {
        // Created on first read: producers almost always assign their own location.
        get => _location ??= new ReaderLocation();
        set => _location = value;
    }
    private ReaderLocation? _location;

    /// <summary>
    /// Source geometry in points when available.
    /// </summary>
    public OfficeDocumentRegion? Region { get; set; }
}

/// <summary>
/// Region or page that likely needs OCR enrichment.
/// </summary>
public sealed class OfficeDocumentOcrCandidate {
    /// <summary>
    /// Stable OCR candidate identifier within the read result.
    /// </summary>
    public string Id { get; set; } = string.Empty;

    /// <summary>
    /// Candidate kind, such as page or image.
    /// </summary>
    public string Kind { get; set; } = string.Empty;

    /// <summary>The place among the candidates of the document before any of them was recognized, when that is known.</summary>
    internal int? Order { get; set; }

    /// <summary>
    /// Human-readable reason why OCR should be considered.
    /// </summary>
    public string? Reason { get; set; }

    /// <summary>
    /// Optional confidence that OCR is needed.
    /// </summary>
    public double? Confidence { get; set; }

    /// <summary>
    /// Related asset identifier when the candidate maps to an image asset.
    /// </summary>
    public string? AssetId { get; set; }

    /// <summary>How the page turns the stored pixels of the asset to show them, when that differs from the asset itself.</summary>
    [JsonInclude]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    internal OfficeImageOrientation? ShownOrientation { get; set; }

    /// <summary>
    /// Number of image resources contributing to this candidate.
    /// </summary>
    public int? ImageCount { get; set; }

    /// <summary>
    /// Number of native text blocks found in the same region or page.
    /// </summary>
    public int? TextBlockCount { get; set; }

    /// <summary>
    /// Source location for this OCR candidate.
    /// </summary>
    public ReaderLocation Location {
        // Created on first read: producers almost always assign their own location.
        get => _location ??= new ReaderLocation();
        set => _location = value;
    }
    private ReaderLocation? _location;

    /// <summary>
    /// Source geometry in points when available.
    /// </summary>
    public OfficeDocumentRegion? Region { get; set; }
}

/// <summary>
/// Diagnostic emitted by a document read adapter.
/// </summary>
public sealed class OfficeDocumentDiagnostic : IOfficeDiagnostic {
    /// <summary>
    /// Diagnostic severity.
    /// </summary>
    public OfficeDiagnosticSeverity Severity { get; init; } = OfficeDiagnosticSeverity.Warning;

    /// <summary>
    /// Stable diagnostic category for host filtering.
    /// </summary>
    public OfficeDocumentDiagnosticCategory Category { get; init; } = OfficeDocumentDiagnosticCategory.General;

    /// <summary>
    /// Stable diagnostic code.
    /// </summary>
    public string Code { get; init; } = string.Empty;

    /// <summary>
    /// Human-readable diagnostic message.
    /// </summary>
    public string Message { get; init; } = string.Empty;

    /// <summary>
    /// Optional component or adapter that emitted the diagnostic.
    /// </summary>
    public string? Source { get; init; }

    /// <summary>
    /// Whether processing can continue without caller intervention, when known.
    /// </summary>
    public bool? IsRecoverable { get; init; }

    /// <summary>
    /// Optional source location for the diagnostic.
    /// </summary>
    public ReaderLocation? Location { get; init; }

    /// <summary>
    /// Stable machine-readable diagnostic details.
    /// </summary>
    public IReadOnlyDictionary<string, string> Attributes { get; init; } = new Dictionary<string, string>();
}

/// <summary>
/// Stable categories for document diagnostics.
/// </summary>
public enum OfficeDocumentDiagnosticCategory {
    /// <summary>Unclassified diagnostic.</summary>
    General = 0,
    /// <summary>Input kind or content detection.</summary>
    Detection,
    /// <summary>Input access, size, or integrity.</summary>
    Input,
    /// <summary>Parsing or format interpretation.</summary>
    Parsing,
    /// <summary>Content loss, truncation, or unsupported content.</summary>
    Content,
    /// <summary>Security, active content, encryption, or signatures.</summary>
    Security,
    /// <summary>Optical character recognition readiness.</summary>
    Ocr,
    /// <summary>Configured execution or output limit.</summary>
    Limit,
    /// <summary>Format adapter-specific diagnostic.</summary>
    Adapter
}

/// <summary>The fractions of an image that the document hides at each edge, as JSON holds them.</summary>
internal sealed class OfficeDocumentAssetCrop {
    public double Left { get; set; }
    public double Top { get; set; }
    public double Right { get; set; }
    public double Bottom { get; set; }
}
