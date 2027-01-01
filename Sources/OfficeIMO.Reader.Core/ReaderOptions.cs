namespace OfficeIMO.Reader;

/// <summary>
/// Options controlling extraction behavior for <see cref="OfficeDocumentReader"/>.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderOptions {
    /// <summary>Optional defaults for file and folder selection. Explicit folder options replace this policy.</summary>
    public ReaderFolderOptions? FolderOptions { get; set; }

    /// <summary>Requested derived representations. Unsupported handlers reject TextAndMetadata and Text before parsing.
    /// The ordinary rich projection is the default.</summary>
    public ReaderProjection Projection { get; set; }

    /// <summary>Set on normalized options when <see cref="ReaderProjection.Text"/> was requested. Handlers then receive
    /// <see cref="ReaderProjection.TextAndMetadata"/>, and the read scope reduces the result to text chunks.</summary>
    internal bool TextOnly { get; set; }

    /// <summary>Optional aggregate resource budgets for a read, including nested inputs.</summary>
    public ReaderResourceLimits? ResourceLimits { get; set; }

    /// <summary>Opt-in native review, formula, visibility and inert package evidence. Null retains ordinary extraction.</summary>
    public ReaderInspectionOptions? Inspection { get; set; }

    /// <summary>
    /// Creates explicit bounded ingestion defaults: 64 MiB input, 50,000 chunks, 32 Mi characters,
    /// 100,000 blocks, 512 assets/128 MiB asset payload, 2,000 nested inputs/256 MiB at depth 8, and 10,000 files or
    /// entries of one folder.
    /// Format-specific security limits continue to apply. Tune these budgets to the host workload.
    /// </summary>
    public static ReaderOptions CreateSafeIngestion() => new ReaderOptions {
        MaxInputBytes = 64L * 1024 * 1024,
        StrictFormatLimits = true,
        OpenXmlMaxCharactersInPart = SafeXmlCharacters,
        OpenXmlMaxPartUncompressedBytes = 32L * 1024 * 1024,
        OpenXmlMaxTotalUncompressedBytes = 128L * 1024 * 1024,
        MaxOpenXmlImageAssets = 512,
        MaxOpenXmlImagePlacementsPerRelationship = 256,
        MaxOpenXmlImageAssetBytes = 32L * 1024 * 1024,
        MaxOpenXmlImageTotalAssetBytes = 128L * 1024 * 1024,
        FolderOptions = new ReaderFolderOptions { MaxFiles = 10_000, MaxTraversalEntries = 10_000 },
        ResourceLimits = new ReaderResourceLimits {
            MaxChunks = 50_000, MaxChunkCharacters = 32L * 1024 * 1024, MaxBlocks = 100_000,
            MaxAssets = 512, MaxAssetBytes = 128L * 1024 * 1024,
            MaxNestedInputBytes = 256L * 1024 * 1024, MaxNestedDocuments = 2_000, MaxNestedDepth = 8
        }
    };
    internal const long DefaultOpenXmlMaxCharactersInPart = 256L * 1024 * 1024;
    internal const long SafeXmlCharacters = 10_000_000L;
    internal const int DefaultMaxTableRows = 1_048_576;
    internal const int DefaultDetectionMaxProbeBytes = 64 * 1024;
    internal const int DefaultDetectionMaxContainerEntries = 512;
    internal const int MaxDetectionProbeBytes = 4 * 1024 * 1024;
    internal const int MaxDetectionContainerEntries = 4096;
    internal const int DefaultMaxOpenXmlImageAssets = 100_000;
    internal const int DefaultMaxOpenXmlImagePlacementsPerRelationship = 10_000;
    internal const long DefaultMaxOpenXmlImageAssetBytes = 64L * 1024L * 1024L;
    internal const long DefaultMaxOpenXmlImageTotalAssetBytes = 512L * 1024L * 1024L;

    /// <summary>
    /// Optional maximum input size in bytes enforced by <see cref="OfficeDocumentReader"/> when reading from a file or seekable stream.
    /// When null, a registered format handler may apply its documented default; otherwise no size limit is enforced.
    /// </summary>
    public long? MaxInputBytes { get; set; }

    // Aggregate ingestion limits must not override the actual handler's default input limit.
    internal long? InputByteBudget { get; set; }

    // Set by CreateSafeIngestion: format handlers then apply their untrusted limits where the caller set none.
    internal bool StrictFormatLimits { get; set; }

    /// <summary>
    /// Default encoding for plain-text input without a Unicode byte-order mark.
    /// Null selects UTF-8, or for text that is not UTF-8 the encoding that clearly fits its beginning, which a warning names.
    /// A BOM takes precedence. Encoding settings are snapshotted per read.
    /// </summary>
    public System.Text.Encoding? TextEncoding { get; set; }

    /// <summary>
    /// Reject invalid byte sequences in plain-text input. When false, replace them with U+FFFD
    /// and emit a source decoding warning. Default: false.
    /// </summary>
    public bool ThrowOnInvalidTextBytes { get; set; }

    /// <summary>
    /// OpenXML security: maximum characters allowed per part when opening OpenXML packages (best-effort).
    /// When null, no configured per-part limit applies; a format reader may still apply its own fixed limit to some parts.
    /// </summary>
    public long? OpenXmlMaxCharactersInPart { get; set; } = DefaultOpenXmlMaxCharactersInPart;

    /// <summary>Optional admission ceiling for one uncompressed part in Word, Excel and PowerPoint package loading.
    /// The native policy applies to ZIP parts and compound streams, including encrypted envelopes.
    /// Null retains the owner's default policy. This is distinct from compressed input and output character limits.</summary>
    public long? OpenXmlMaxPartUncompressedBytes { get; set; }

    /// <summary>Optional admission ceiling for aggregate uncompressed part sizes in Word, Excel and PowerPoint packages.
    /// Native package declarations are checked before model construction; this is not a hard process-memory or
    /// total repeated decoding-work guarantee. Null retains the owner's default policy.</summary>
    public long? OpenXmlMaxTotalUncompressedBytes { get; set; }

    /// <summary>
    /// OpenXML security: maximum image asset entries emitted from an Office package. Default: 100,000.
    /// When null, no image asset entry limit is enforced. Pictures beyond the limit are left out with a
    /// <see cref="OfficeDocumentDiagnosticCategory.Limit"/> warning; the text and the other pictures are kept.
    /// </summary>
    public int? MaxOpenXmlImageAssets { get; set; } = DefaultMaxOpenXmlImageAssets;

    /// <summary>
    /// Optional password used to open encrypted Office files when the selected reader engine supports decryption.
    /// </summary>
    public string? OpenPassword { get; set; }

    /// <summary>
    /// OpenXML security: maximum placements emitted for one image relationship. Default: 10,000.
    /// When null, no per-relationship placement limit is enforced. Further placements are left out with a warning.
    /// </summary>
    public int? MaxOpenXmlImagePlacementsPerRelationship { get; set; } = DefaultMaxOpenXmlImagePlacementsPerRelationship;

    /// <summary>
    /// OpenXML security: maximum bytes read from a single image part. Default: 64 MiB.
    /// When null, no individual image payload limit is enforced. A larger picture is listed without its content, with a warning.
    /// </summary>
    public long? MaxOpenXmlImageAssetBytes { get; set; } = DefaultMaxOpenXmlImageAssetBytes;

    /// <summary>
    /// OpenXML security: maximum unique image payload bytes retained while extracting assets. Default: 512 MiB per document.
    /// Repeated placements of the same image part count once toward this limit.
    /// When null, no total image payload limit is enforced. Pictures beyond the limit are listed without their content, with a warning.
    /// </summary>
    public long? MaxOpenXmlImageTotalAssetBytes { get; set; } = DefaultMaxOpenXmlImageTotalAssetBytes;

    /// <summary>
    /// Maximum time one read may spend laying out or rendering pages, such as Word page locations or DjVu page images.
    /// Default: <see cref="System.Threading.Timeout.InfiniteTimeSpan"/>.
    /// </summary>
    /// <remarks>
    /// The limit uses the shared image-export deadline, so exceeding it throws <c>OfficeImageExportTimeoutException</c>
    /// (a <see cref="TimeoutException"/>) rather than <see cref="OperationCanceledException"/>. Cancelling the caller's
    /// token still throws <see cref="OperationCanceledException"/>. Routes that do not lay out pages ignore the limit.
    /// A format option with its own render timeout, such as <c>ReaderWordOptions.PageLocationOptions</c>, uses the
    /// shorter of the two.
    /// </remarks>
    public TimeSpan LayoutTimeout { get; set; } = Timeout.InfiniteTimeSpan;

    /// <summary>
    /// Maximum characters per emitted chunk (best-effort).
    /// </summary>
    public int MaxChars { get; set; } = 8_000;

    /// <summary>
    /// Maximum number of rows included per table (best-effort). Default: 1,048,576, the rows of a full Excel worksheet.
    /// A table cut by this limit is marked <see cref="ReaderTable.Truncated"/> and reported as a warning.
    /// </summary>
    public int MaxTableRows { get; set; } = DefaultMaxTableRows;

    /// <summary>
    /// When true, computes source/chunk hashes for incremental indexing workflows. Default: true.
    /// </summary>
    public bool ComputeHashes { get; set; } = true;

    /// <summary>
    /// Controls extension/content detection during reads. The default inspects content only when the extension is unknown.
    /// </summary>
    public ReaderDetectionMode DetectionMode { get; set; } = ReaderDetectionMode.ContentWhenUnknown;

    /// <summary>
    /// Maximum prefix bytes inspected when content detection runs. Default: 64 KiB.
    /// </summary>
    public int DetectionMaxProbeBytes { get; set; } = DefaultDetectionMaxProbeBytes;

    /// <summary>
    /// Maximum ZIP entries inspected when classifying Office, Visio, EPUB, and ZIP containers. Default: 512.
    /// </summary>
    public int DetectionMaxContainerEntries { get; set; } = DefaultDetectionMaxContainerEntries;

    /// <summary>Inspect container structure when classifying content during reads. Default: true.</summary>
    public bool DetectionInspectContainers { get; set; } = true;

    /// <summary>Opens the local file that <see cref="OfficeDocumentReader.ReadDocumentAsync(string, ReaderOptions?, CancellationToken)"/> reads.
    /// Set by hosts that limit which folders may be read. The result stays that of a path read.</summary>
    internal Func<string, FileStream>? OpenFile { get; set; }

    /// <summary>The path behind the stream that is being read, set while <see cref="OpenFile"/> applies.</summary>
    internal string? LocalPath { get; set; }

    // A plain copy for owners that clone without validating; NormalizeOptions adds the checks when a read starts.
    internal ReaderOptions Copy() {
        var copy = (ReaderOptions)MemberwiseClone();
        copy.FolderOptions = FolderOptions?.Copy();
        copy.ResourceLimits = ResourceLimits?.Copy();
        copy.Inspection = Inspection?.Copy();
        copy.TextEncoding = TextEncoding == null ? null : (System.Text.Encoding)TextEncoding.Clone();
        return copy;
    }
}

/// <summary>
/// Options controlling folder enumeration for <see cref="OfficeDocumentReader.EnumerateFolder"/>.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderFolderOptions {
    internal const int MaxLinkedTraversalEntries = 1_000_000;

    /// <summary>
    /// When true, enumerates all subdirectories. Default: true.
    /// </summary>
    public bool Recurse { get; set; } = true;

    /// <summary>
    /// Maximum number of supported files read. There is no limit by default. A folder read that leaves files out adds a
    /// warning to the last document and chunk it returns. <see cref="OfficeDocumentReader.EnumerateDocumentPathOutcomes"/>
    /// reports the limit when only paths are listed.
    /// </summary>
    public int MaxFiles { get; set; } = int.MaxValue;

    /// <summary>
    /// Maximum raw file-system entries inspected before filtering and deterministic sorting. There is no limit by default,
    /// except 1,000,000 entries when <see cref="SkipReparsePoints"/> is false, because links can form a loop. A folder with
    /// more entries is refused before its first file is read.
    /// </summary>
    public int MaxTraversalEntries { get; set; } = int.MaxValue;

    /// <summary>
    /// Optional maximum total bytes accepted for parsing across the folder operation.
    /// Files whose known size exceeds the remaining budget are skipped before their format handler runs.
    /// When source size metadata is unavailable, the cap is enforced after parsing as a best-effort fallback.
    /// When null, no cap is enforced.
    /// </summary>
    public long? MaxTotalBytes { get; set; }

    /// <summary>
    /// Optional allowed extensions (lower/upper insensitive). When null, a default set plus
    /// currently registered custom handler extensions is used.
    /// Examples: ".docx", ".xlsx", ".pptx", ".md".
    /// </summary>
    public IReadOnlyList<string>? Extensions { get; set; }

    /// <summary>
    /// When true, directory traversal skips file and directory reparse points (junctions/symlinks). Default: true.
    /// </summary>
    public bool SkipReparsePoints { get; set; } = true;

    /// <summary>
    /// When true, folder traversal is deterministic (ordinal path ordering). Default: true.
    /// </summary>
    public bool DeterministicOrder { get; set; } = true;

    internal ReaderFolderOptions Copy() {
        var copy = (ReaderFolderOptions)MemberwiseClone();
        copy.Extensions = Extensions?.ToArray();
        return copy;
    }
}
