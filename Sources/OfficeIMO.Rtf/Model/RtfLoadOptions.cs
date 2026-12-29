namespace OfficeIMO.Rtf;

/// <summary>
/// Options controlling RTF parsing and semantic binding.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class RtfLoadOptions {
    /// <summary>Retains binary source slices and defers picture/object byte materialization until explicit native access or save. Default: false.</summary>
    /// <remarks>Syntax, source-size, binary declaration and semantic payload limits still apply. This does not enable embedded objects.
    /// Sources declaring fromhtml with pict or objdata destinations are unsupported in this profile because their HTML baseline
    /// requires eager semantic binary serialization; the ordinary profile remains available.</remarks>
    public bool DeferBinaryPayloads { get; set; }
    /// <summary>
    /// Creates the tightly bounded profile for RTF received from an untrusted source: 16 MiB of input and smaller
    /// budgets than the defaults. As with the defaults, embedded OLE objects and file-table references are
    /// omitted from the semantic model.
    /// </summary>
    public static RtfLoadOptions UntrustedDefaults => new RtfLoadOptions {
        MaxInputBytes = 16L * 1024 * 1024,
        Limits = RtfReadLimits.CreateUntrusted()
    };

    /// <summary>
    /// Creates the former permissive compatibility profile. This profile has no size or count limits,
    /// materializes embedded objects and file references, and accepts every hyperlink scheme. Use it only
    /// for trusted inputs when preserving legacy behavior is more important than bounded ingestion.
    /// </summary>
    public static RtfLoadOptions CreateCompatibilityProfile() => new RtfLoadOptions {
        Limits = RtfReadLimits.CreateUnbounded(),
        MaxInputBytes = long.MaxValue,
        ReadEmbeddedObjects = true,
        ReadFileReferences = true,
        HyperlinkPolicy = RtfHyperlinkReadPolicy.AllowAll
    };

    /// <summary>Maximum source bytes accepted by byte, file and stream loading. Defaults to 256 MiB.</summary>
    /// <exception cref="ArgumentOutOfRangeException">The value is zero or negative.</exception>
    public long MaxInputBytes {
        get => _maxInputBytes;
        set => _maxInputBytes = value > 0 ? value : throw new ArgumentOutOfRangeException(nameof(MaxInputBytes), value, "The limit must be positive.");
    }

    private long _maxInputBytes = 256L * 1024 * 1024;

    /// <summary>Resource budgets applied by the tokenizer, syntax parser and semantic binder.</summary>
    public RtfReadLimits Limits { get; set; } = new RtfReadLimits();

    /// <summary>Whether OLE object destinations are materialized in the semantic model.</summary>
    public bool ReadEmbeddedObjects { get; set; }

    /// <summary>Whether file-table destinations are materialized in the semantic model.</summary>
    public bool ReadFileReferences { get; set; }

    /// <summary>Controls hyperlink field targets materialized in the semantic model.</summary>
    public RtfHyperlinkReadPolicy HyperlinkPolicy { get; set; } = RtfHyperlinkReadPolicy.WebAndMailOnly;

    /// <summary>Whether unsupported destinations should produce warning diagnostics.</summary>
    public bool WarnOnUnsupportedDestinations { get; set; } = true;

    /// <summary>Whether unsupported ANSI code pages should produce warning diagnostics before falling back to Windows-1252.</summary>
    public bool WarnOnUnsupportedCodePages { get; set; } = true;

    /// <summary>
    /// Encoding used to decode streams and files before parsing. Null (the default) reads the bytes as RTF's 8-bit source and
    /// keeps them for lossless saves; RTF escapes and code pages declare the text encoding.
    /// </summary>
    public Encoding? Encoding { get; set; }

    /// <summary>Receives the read report, with the parser and binder diagnostics, once for each load or parse.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }
}

/// <summary>
/// Resource budgets for RTF reading. Limits must be positive; a nullable limit set to null is not enforced.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class RtfReadLimits {
    /// <summary>Default maximum nested group depth accepted by the parser.</summary>
    public static int DefaultMaxDepth => 128;

    /// <summary>Maximum depth used by the explicit legacy compatibility profile.</summary>
    public static int CompatibilityMaxDepth => 512;

    /// <summary>Replaces every size and count limit that still has its default value with the untrusted one.</summary>
    internal void TightenDefaults() {
        RtfReadLimits usual = new RtfReadLimits(), tight = CreateUntrusted();
        if (MaxInputCharacters == usual.MaxInputCharacters) MaxInputCharacters = tight.MaxInputCharacters;
        if (MaxTokens == usual.MaxTokens) MaxTokens = tight.MaxTokens;
        if (MaxGroups == usual.MaxGroups) MaxGroups = tight.MaxGroups;
        if (MaxTextCharacters == usual.MaxTextCharacters) MaxTextCharacters = tight.MaxTextCharacters;
        if (MaxBinaryPayloadBytes == usual.MaxBinaryPayloadBytes) MaxBinaryPayloadBytes = tight.MaxBinaryPayloadBytes;
        if (MaxTotalBinaryBytes == usual.MaxTotalBinaryBytes) MaxTotalBinaryBytes = tight.MaxTotalBinaryBytes;
        if (MaxImages == usual.MaxImages) MaxImages = tight.MaxImages;
        if (MaxImageBytes == usual.MaxImageBytes) MaxImageBytes = tight.MaxImageBytes;
        if (MaxTotalImageBytes == usual.MaxTotalImageBytes) MaxTotalImageBytes = tight.MaxTotalImageBytes;
        if (MaxObjects == usual.MaxObjects) MaxObjects = tight.MaxObjects;
        if (MaxObjectBytes == usual.MaxObjectBytes) MaxObjectBytes = tight.MaxObjectBytes;
        if (MaxTotalObjectBytes == usual.MaxTotalObjectBytes) MaxTotalObjectBytes = tight.MaxTotalObjectBytes;
        if (MaxSemanticBlocks == usual.MaxSemanticBlocks) MaxSemanticBlocks = tight.MaxSemanticBlocks;
    }

    internal static RtfReadLimits CreateUntrusted() => new RtfReadLimits {
        MaxInputCharacters = 16 * 1024 * 1024,
        MaxTokens = 1_000_000,
        MaxGroups = 250_000,
        MaxTextCharacters = 8_000_000,
        MaxBinaryPayloadBytes = 4 * 1024 * 1024,
        MaxTotalBinaryBytes = 8L * 1024 * 1024,
        MaxImages = 256,
        MaxImageBytes = 4 * 1024 * 1024,
        MaxTotalImageBytes = 8L * 1024 * 1024,
        MaxObjects = 32,
        MaxObjectBytes = 4 * 1024 * 1024,
        MaxTotalObjectBytes = 8L * 1024 * 1024,
        MaxSemanticBlocks = 100_000
    };

    internal static RtfReadLimits CreateUnbounded() => new RtfReadLimits {
        MaxDepth = CompatibilityMaxDepth,
        MaxInputCharacters = null,
        MaxTokens = null,
        MaxGroups = null,
        MaxTextCharacters = null,
        MaxBinaryPayloadBytes = null,
        MaxTotalBinaryBytes = null,
        MaxImages = null,
        MaxImageBytes = null,
        MaxTotalImageBytes = null,
        MaxObjects = null,
        MaxObjectBytes = null,
        MaxTotalObjectBytes = null,
        MaxSemanticBlocks = null
    };

    /// <summary>Maximum nesting depth for RTF groups and semantic tables.</summary>
    public int MaxDepth { get; set; } = DefaultMaxDepth;

    /// <summary>Maximum source characters accepted before tokenization.</summary>
    public int? MaxInputCharacters { get; set; } = 256 * 1024 * 1024;

    /// <summary>Maximum number of tokenizer output tokens, including the end-of-file token.</summary>
    public int? MaxTokens { get; set; } = 32_000_000;

    /// <summary>Maximum number of source groups.</summary>
    public int? MaxGroups { get; set; } = 8_000_000;

    /// <summary>Maximum total number of source text characters represented by text tokens.</summary>
    public long? MaxTextCharacters { get; set; } = 256L * 1024 * 1024;

    /// <summary>Maximum bytes in one <c>\bin</c> payload.</summary>
    public int? MaxBinaryPayloadBytes { get; set; } = 64 * 1024 * 1024;

    /// <summary>Maximum total bytes across <c>\bin</c> payloads.</summary>
    public long? MaxTotalBinaryBytes { get; set; } = 256L * 1024 * 1024;

    /// <summary>Maximum number of semantic images.</summary>
    public int? MaxImages { get; set; } = 10_000;

    /// <summary>Maximum decoded bytes in one semantic image.</summary>
    public int? MaxImageBytes { get; set; } = 64 * 1024 * 1024;

    /// <summary>Maximum decoded bytes across semantic images.</summary>
    public long? MaxTotalImageBytes { get; set; } = 256L * 1024 * 1024;

    /// <summary>Maximum number of semantic embedded or linked objects.</summary>
    public int? MaxObjects { get; set; } = 1_000;

    /// <summary>Maximum decoded bytes in one semantic object.</summary>
    public int? MaxObjectBytes { get; set; } = 64 * 1024 * 1024;

    /// <summary>Maximum decoded bytes across semantic objects.</summary>
    public long? MaxTotalObjectBytes { get; set; } = 256L * 1024 * 1024;

    /// <summary>Maximum number of semantic document blocks produced by binding.</summary>
    public int? MaxSemanticBlocks { get; set; } = 5_000_000;

    /// <summary>Returns an independent copy of these limits.</summary>
    public RtfReadLimits Clone() => (RtfReadLimits)MemberwiseClone();
}
