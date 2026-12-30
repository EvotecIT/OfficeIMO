namespace OfficeIMO.Reader;

/// <summary>
/// Custom handler registration model for configuring an <see cref="OfficeDocumentReaderBuilder"/>
/// without hard dependencies.
/// </summary>
public sealed class ReaderHandlerRegistration {
    /// <summary>Whether the handler prevents secondary rich projections when TextAndMetadata is requested.
    /// Default false: Core rejects an unsupported projection rather than silently performing a full read.</summary>
    public bool SupportsTextAndMetadata { get; set; }
    /// <summary>Exact registered source extensions supporting TextAndMetadata. Empty means every source form
    /// accepted by a supporting handler; a nonempty list excludes its other legacy or specialized formats.</summary>
    public IReadOnlyList<string> TextAndMetadataExtensions { get; set; } = Array.Empty<string>();

    /// <summary>Per-extension extraction declarations. Omitted extensions remain explicitly unqualified.</summary>
    public IReadOnlyList<ReaderFormatQualification> FormatQualifications { get; set; } = Array.Empty<ReaderFormatQualification>();

    /// <summary>
    /// Stable unique identifier for this handler (for example: "officeimo.reader.epub").
    /// </summary>
    public string Id { get; set; } = string.Empty;

    /// <summary>
    /// Optional display name shown in capability listings.
    /// </summary>
    public string? DisplayName { get; set; }

    /// <summary>
    /// Optional handler description shown in capability listings.
    /// </summary>
    public string? Description { get; set; }

    /// <summary>
    /// Identifies whether the handler is supplied by OfficeIMO or by an application/integration.
    /// Custom is the safe default for registrations created by consumers.
    /// </summary>
    public ReaderHandlerOrigin Origin { get; set; } = ReaderHandlerOrigin.Custom;

    /// <summary>
    /// Kind advertised by this handler for detect/capability workflows.
    /// </summary>
    public ReaderInputKind Kind { get; set; } = ReaderInputKind.Unknown;

    /// <summary>
    /// Gets or sets whether this handler may be selected as the sole custom fallback for a detected
    /// <see cref="Kind"/> when no registered extension matches. Default: true.
    /// Set false for extension-specific formats that share a broader detected kind.
    /// </summary>
    public bool UseDetectedKindFallback { get; set; } = true;

    /// <summary>
    /// File extensions handled by this registration (for example: ".epub", ".zip").
    /// </summary>
    public IReadOnlyList<string> Extensions { get; set; } = Array.Empty<string>();

    /// <summary>
    /// Path-based reader delegate.
    /// </summary>
    public Func<string, ReaderOptions, CancellationToken, IEnumerable<ReaderChunk>>? ReadPath { get; set; }

    /// <summary>
    /// Stream-based reader delegate.
    /// </summary>
    public Func<Stream, string?, ReaderOptions, CancellationToken, IEnumerable<ReaderChunk>>? ReadStream { get; set; }

    /// <summary>Whether ReadPath yields chunks before the complete document is materialized. Default: false.</summary>
    public bool SupportsIncrementalPath { get; set; }

    /// <summary>Whether ReadStream yields chunks without making a complete input snapshot. Default: false.</summary>
    public bool SupportsIncrementalStream { get; set; }

    /// <summary>
    /// Optional path-based rich document reader delegate. When present,
    /// <see cref="OfficeDocumentReader.ReadDocument(string, ReaderOptions?, CancellationToken)"/>
    /// dispatches directly to this delegate instead of rebuilding a generic result from chunks.
    /// </summary>
    public Func<string, ReaderOptions, CancellationToken, OfficeDocumentReadResult>? ReadDocumentPath { get; set; }

    /// <summary>Optional reader for directory packages identified by this handler's exact registered extensions.</summary>
    /// <remarks>The handler owns bounded traversal, physical-root and link validation, cancellation, and snapshot hashing.
    /// It must report the aggregate physical file bytes in Source.Length and enforce ReaderOptions.MaxInputBytes.
    /// A registered package is ingested as one document, without traversing its contents as a folder.</remarks>
    public Func<string, ReaderOptions, CancellationToken, OfficeDocumentReadResult>? ReadDirectoryBundle { get; set; }

    /// <summary>
    /// Optional stream-based rich document reader delegate. The delegate must not close the caller-owned stream.
    /// When present, <see cref="OfficeDocumentReader.ReadDocument(Stream, string?, ReaderOptions?, CancellationToken)"/>
    /// dispatches directly to this delegate instead of rebuilding a generic result from chunks.
    /// </summary>
    public Func<Stream, string?, ReaderOptions, CancellationToken, OfficeDocumentReadResult>? ReadDocumentStream { get; set; }

    /// <summary>
    /// Optional native asynchronous path-based rich document reader delegate.
    /// </summary>
    public Func<string, ReaderOptions, CancellationToken, Task<OfficeDocumentReadResult>>? ReadDocumentPathAsync { get; set; }

    /// <summary>
    /// Optional native asynchronous stream-based rich document reader delegate. The delegate must not close the caller-owned stream.
    /// </summary>
    public Func<Stream, string?, ReaderOptions, CancellationToken, Task<OfficeDocumentReadResult>>? ReadDocumentStreamAsync { get; set; }

    /// <summary>
    /// Optional bounded content probe used when structural detection finds a container but cannot determine
    /// the inner format. The probe must restore caller-visible stream position and return false for non-matches.
    /// </summary>
    public Func<Stream, string?, ReaderOptions, CancellationToken, bool>? ProbeStream { get; set; }

    /// <summary>
    /// Optional bounded validator used only when this handler owns the exact source extension but
    /// <see cref="ReaderDetectionMode.PreferContent"/> reports a content mismatch. Return true to
    /// retain extension routing for a source that the handler recognizes. The delegate must not
    /// close the caller-owned stream; Core restores caller-visible stream position after validation.
    /// </summary>
    public Func<Stream, string?, ReaderOptions, CancellationToken, bool>? ExtensionValidationProbeStream { get; set; }

    /// <summary>
    /// Optional mapping from an exception this handler's engine throws to a stable <see cref="ReaderErrorCodes"/> value,
    /// such as a native password exception to <see cref="ReaderErrorCodes.PasswordRequired"/>. Return null to use the
    /// common classification. The delegate must not throw.
    /// </summary>
    public Func<Exception, string?>? ClassifyReadError { get; set; }

    // Only built-in adapters with an ownership-safe load path can borrow the private snapshot.
    internal bool AcceptsOwnedSnapshot { get; set; }

    // A strict path handler also protects content detection before the kind is known.
    // Internal because consumers do not otherwise need to change Reader path-opening policy.
    internal Func<string, FileStream>? OpenPathForContentDetection { get; set; }

    /// <summary>
    /// Optional advertised default max input bytes for this handler.
    /// Null means "no handler-specific default advertised".
    /// </summary>
    public long? DefaultMaxInputBytes { get; set; }

    /// <summary>
    /// Optional per-extension default input limits. Keys are normalized like <see cref="Extensions"/>
    /// and must name extensions claimed by this handler. A matching value overrides
    /// <see cref="DefaultMaxInputBytes"/> before Reader buffers or opens the source.
    /// </summary>
    public IReadOnlyDictionary<string, long> DefaultMaxInputBytesByExtension { get; set; } =
        new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Optional absolute handler ceiling. Unlike <see cref="DefaultMaxInputBytes"/>, callers cannot
    /// raise this value through <see cref="ReaderOptions.MaxInputBytes"/>; Core combines both by
    /// taking the minimum before it creates a stream snapshot.
    /// </summary>
    public long? MaxInputBytesCeiling { get; set; }

    /// <summary>Ceiling applied before buffering when the read uses <see cref="ReaderOptions.CreateSafeIngestion"/>.</summary>
    internal long? SafeIngestionMaxInputBytes { get; set; }

    /// <summary>
    /// Optional number of leading bytes required by <see cref="ResolveMaxInputBytesFromPrefix"/>.
    /// Core reads this bounded prefix before completing a stream snapshot so a shared extension can
    /// select a stricter limit from content without lowering the normal format's advertised ceiling.
    /// </summary>
    public int InputLimitProbeBytes { get; set; }

    /// <summary>
    /// Optional deterministic resolver for a stricter content-specific input limit. Return null to
    /// retain the handler or per-extension default. A returned value is combined with that default
    /// and any caller limit by taking the minimum.
    /// </summary>
    public Func<ReadOnlyMemory<byte>, long?>? ResolveMaxInputBytesFromPrefix { get; set; }

    /// <summary>
    /// Defines whether Core derives the source hash from <see cref="ReaderOptions.ComputeHashes"/>
    /// or leaves source-hash ownership to the format handler.
    /// </summary>
    public ReaderSourceHashBehavior SourceHashBehavior { get; set; } = ReaderSourceHashBehavior.InheritReaderOptions;

    /// <summary>
    /// Advertised warning model for this handler.
    /// </summary>
    public ReaderWarningBehavior WarningBehavior { get; set; } = ReaderWarningBehavior.Mixed;

    /// <summary>
    /// True when this handler advertises deterministic chunk ordering/output for identical input.
    /// </summary>
    public bool DeterministicOutput { get; set; } = true;
}

/// <summary>
/// Immutable capability descriptor for configured handlers.
/// </summary>
public sealed class ReaderHandlerCapability {
    /// <summary>Whether this handler supports text and metadata extraction without secondary rich projections.</summary>
    public bool SupportsTextAndMetadata { get; set; }
    /// <summary>Supported source-extension subset for TextAndMetadata; empty means no extension restriction.</summary>
    public IReadOnlyList<string> TextAndMetadataExtensions { get; set; } = Array.Empty<string>();

    /// <summary>Per-extension extraction declarations, independent of delegate availability.</summary>
    public IReadOnlyList<ReaderFormatQualification> FormatQualifications { get; set; } = Array.Empty<ReaderFormatQualification>();

    /// <summary>Whether the handler supports incremental path output without document processors.</summary>
    public bool SupportsIncrementalPath { get; set; }

    /// <summary>Whether the handler supports forward incremental stream output without document processors.</summary>
    public bool SupportsIncrementalStream { get; set; }
    /// <summary>
    /// Stable unique handler identifier.
    /// </summary>
    public string Id { get; set; } = string.Empty;

    /// <summary>
    /// Human-readable name.
    /// </summary>
    public string DisplayName { get; set; } = string.Empty;

    /// <summary>
    /// Optional handler description.
    /// </summary>
    public string? Description { get; set; }

    /// <summary>
    /// Advertised input kind.
    /// </summary>
    public ReaderInputKind Kind { get; set; }

    /// <summary>
    /// Extensions served by this handler.
    /// </summary>
    public IReadOnlyList<string> Extensions { get; set; } = Array.Empty<string>();

    /// <summary>
    /// Identifies whether the handler is supplied by OfficeIMO or by an application/integration.
    /// </summary>
    public ReaderHandlerOrigin Origin { get; set; }

    /// <summary>
    /// True when path-based read delegate is available.
    /// </summary>
    public bool SupportsPath { get; set; }

    /// <summary>
    /// True when stream-based read delegate is available.
    /// </summary>
    public bool SupportsStream { get; set; }

    /// <summary>
    /// True when the handler supplies a native path-based <see cref="OfficeDocumentReadResult"/> projection.
    /// </summary>
    public bool SupportsDocumentPath { get; set; }

    /// <summary>True when the handler explicitly reads directory packages as individual documents.</summary>
    public bool SupportsDirectoryBundle { get; set; }

    /// <summary>
    /// True when the handler supplies a native stream-based <see cref="OfficeDocumentReadResult"/> projection.
    /// </summary>
    public bool SupportsDocumentStream { get; set; }

    /// <summary>
    /// True when the handler supplies a native asynchronous path reader.
    /// </summary>
    public bool SupportsAsyncPath { get; set; }

    /// <summary>
    /// True when the handler supplies a native asynchronous stream reader.
    /// </summary>
    public bool SupportsAsyncStream { get; set; }

    /// <summary>
    /// Capability schema identifier for host integration contracts.
    /// </summary>
    public string SchemaId { get; set; } = ReaderCapabilitySchema.Id;

    /// <summary>
    /// Capability schema version for host integration contracts.
    /// </summary>
    public int SchemaVersion { get; set; } = ReaderCapabilitySchema.Version;

    /// <summary>
    /// Optional advertised default max input bytes for this handler.
    /// Null means no handler-specific default is advertised.
    /// </summary>
    public long? DefaultMaxInputBytes { get; set; }

    /// <summary>Advertised per-extension overrides for <see cref="DefaultMaxInputBytes"/>.</summary>
    public IReadOnlyDictionary<string, long> DefaultMaxInputBytesByExtension { get; set; } =
        new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Advertised warning model for this handler.
    /// </summary>
    public ReaderWarningBehavior WarningBehavior { get; set; } = ReaderWarningBehavior.Mixed;

    /// <summary>
    /// True when this handler advertises deterministic chunk ordering/output for identical input.
    /// </summary>
    public bool DeterministicOutput { get; set; } = true;
}

/// <summary>
/// Stable capability schema contract values exposed by the Reader capability APIs.
/// </summary>
public static class ReaderCapabilitySchema {
    /// <summary>
    /// Stable schema identifier.
    /// </summary>
    public const string Id = "officeimo.reader.capability";

    /// <summary>
    /// Current schema version.
    /// </summary>
    public const int Version = 7;
}

/// <summary>Identifies the publisher of a configured Reader handler.</summary>
public enum ReaderHandlerOrigin {
    /// <summary>A handler registered by an application or third-party integration.</summary>
    Custom = 0,
    /// <summary>A handler supplied by an OfficeIMO Reader package.</summary>
    OfficeIMO = 1
}

/// <summary>
/// Advertised warning behavior model for reader handlers.
/// </summary>
public enum ReaderWarningBehavior {
    /// <summary>
    /// Handler may both emit warning chunks and throw exceptions, depending on scenario.
    /// </summary>
    Mixed = 0,
    /// <summary>
    /// Handler prefers warning chunks over throwing for recoverable issues.
    /// </summary>
    WarningChunksOnly = 1,
    /// <summary>
    /// Handler prefers exception-based signaling for issues.
    /// </summary>
    ExceptionsOnly = 2
}

/// <summary>Defines which layer owns source-hash computation for a Reader handler.</summary>
public enum ReaderSourceHashBehavior {
    /// <summary>Core computes the source hash when <see cref="ReaderOptions.ComputeHashes"/> is enabled.</summary>
    InheritReaderOptions = 0,
    /// <summary>The format handler decides whether to compute and expose a source hash.</summary>
    HandlerManaged = 1
}

/// <summary>
/// Machine-readable capability manifest for host discovery/integration.
/// </summary>
public sealed class ReaderCapabilityManifest {
    /// <summary>
    /// Capability schema identifier.
    /// </summary>
    public string SchemaId { get; set; } = ReaderCapabilitySchema.Id;

    /// <summary>
    /// Capability schema version.
    /// </summary>
    public int SchemaVersion { get; set; } = ReaderCapabilitySchema.Version;

    /// <summary>
    /// Discovered handler capabilities included in this manifest.
    /// </summary>
    public IReadOnlyList<ReaderHandlerCapability> Handlers { get; set; } = Array.Empty<ReaderHandlerCapability>();
}
