namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    /// <summary>Builds the envelope and summary from final format-owned collections without constructing disposable chunk-derived pages.</summary>
    internal static OfficeDocumentReadResult CreateRichDocumentResult(IReadOnlyList<ReaderChunk> chunks,
        ReaderInputKind kind, OfficeDocumentSource source, IEnumerable<string> capabilities,
        IReadOnlyList<OfficeDocumentBlock> blocks, IReadOnlyList<ReaderTable> tables, IReadOnlyList<OfficeDocumentPage> pages,
        IReadOnlyList<OfficeDocumentAsset> assets, IReadOnlyList<OfficeDocumentLink> links) => new() {
        Kind = kind, Source = source, Chunks = chunks, Blocks = blocks, Tables = tables, Pages = pages, Assets = assets, Links = links,
        Markdown = IsTextAndMetadataProjection ? null : BuildChunkDocumentMarkdown(chunks),
        CapabilitiesUsed = BuildChunkDocumentCapabilities(kind).Concat(capabilities)
            .Where(static value => !string.IsNullOrWhiteSpace(value)).Distinct(StringComparer.Ordinal).ToArray(),
        Metadata = BuildChunkDocumentMetadata(kind, chunks, blocks, tables, Array.Empty<ReaderVisual>(), pages, assets)
    };

    /// <summary>
    /// Creates the shared v5 document envelope from adapter-produced chunks and optional source data.
    /// </summary>
    /// <remarks>
    /// Format adapters can use this method for the common chunk, table, visual, page, metadata,
    /// diagnostic, and OCR-candidate projection before adding format-owned rich structures.
    /// </remarks>
    public static OfficeDocumentReadResult CreateDocumentResult(
        IEnumerable<ReaderChunk> chunks,
        ReaderInputKind fallbackKind,
        OfficeDocumentSource? source = null,
        IEnumerable<string>? capabilities = null,
        IReadOnlyList<OfficeDocumentAsset>? assets = null) =>
        CreateDocumentResult(chunks, fallbackKind, source, capabilities, assets, ocrCandidates: null);

    /// <summary>
    /// Creates the shared v5 document envelope with adapter-produced OCR candidates.
    /// </summary>
    public static OfficeDocumentReadResult CreateDocumentResult(
        IEnumerable<ReaderChunk> chunks,
        ReaderInputKind fallbackKind,
        OfficeDocumentSource? source,
        IEnumerable<string>? capabilities,
        IReadOnlyList<OfficeDocumentAsset>? assets,
        IReadOnlyList<OfficeDocumentOcrCandidate>? ocrCandidates) {
        ArgumentNullException.ThrowIfNull(chunks);
        ReaderChunk[] materializedChunks = chunks.ToArray();
        ReaderChunk? first = materializedChunks.Length == 0 ? null : materializedChunks[0];
        OfficeDocumentSource effectiveSource = source ?? new OfficeDocumentSource {
            Path = first?.Location.Path,
            SourceId = first?.SourceId,
            SourceHash = first?.SourceHash,
            LastWriteUtc = first?.SourceLastWriteUtc,
            Length = first?.SourceLength
        };
        string sourceName = effectiveSource.Path ?? first?.Location.Path ?? "memory";
        OfficeDocumentReadResult result = BuildChunkDocumentResult(
            materializedChunks,
            sourceName,
            fallbackKind,
            effectiveSource,
            assets,
            ocrCandidates: ocrCandidates);
        if (capabilities != null) {
            result.CapabilitiesUsed = result.CapabilitiesUsed
                .Concat(capabilities)
                .Where(static capability => !string.IsNullOrWhiteSpace(capability))
                .Distinct(StringComparer.Ordinal)
                .ToArray();
        }
        return result;
    }

    /// <summary>
    /// Creates the document envelope for a reader that then supplies its own blocks, tables and pages through
    /// <see cref="EnrichDocumentResult"/>. It skips the chunk-derived blocks, tables, pages, OCR candidates and summary
    /// metadata that enrichment replaces; everything else matches
    /// <see cref="CreateDocumentResult(IEnumerable{ReaderChunk}, ReaderInputKind, OfficeDocumentSource?, IEnumerable{string}?, IReadOnlyList{OfficeDocumentAsset}?)"/>.
    /// </summary>
    internal static OfficeDocumentReadResult CreateResultToEnrich(IReadOnlyList<ReaderChunk> chunks, ReaderInputKind kind,
        IEnumerable<string> capabilities, IReadOnlyList<OfficeDocumentAsset>? assets = null) {
        ReaderChunk? first = chunks.Count == 0 ? null : chunks[0];
        bool lean = IsTextAndMetadataProjection;
        return new OfficeDocumentReadResult {
            Kind = kind,
            Source = new OfficeDocumentSource {
                Path = first?.Location.Path,
                SourceId = first?.SourceId,
                SourceHash = first?.SourceHash,
                LastWriteUtc = first?.SourceLastWriteUtc,
                Length = first?.SourceLength
            },
            CapabilitiesUsed = BuildChunkDocumentCapabilities(kind).Concat(capabilities)
                .Where(static capability => !string.IsNullOrWhiteSpace(capability))
                .Distinct(StringComparer.Ordinal).ToArray(),
            Markdown = lean ? null : BuildChunkDocumentMarkdown(chunks),
            Chunks = chunks,
            Visuals = lean ? Array.Empty<ReaderVisual>() : ExtractVisuals(chunks).ToArray(),
            Diagnostics = BuildChunkDocumentDiagnostics(chunks, Array.Empty<OfficeDocumentOcrCandidate>(), null),
            Assets = assets == null || assets.Count == 0 ? Array.Empty<OfficeDocumentAsset>() : assets.ToArray(),
            Links = Array.Empty<OfficeDocumentLink>(),
            Forms = Array.Empty<OfficeDocumentFormField>()
        };
    }
}
