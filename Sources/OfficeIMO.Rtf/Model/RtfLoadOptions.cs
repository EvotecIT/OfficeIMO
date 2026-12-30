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
        set {
            _maxInputBytes = value > 0 ? value : throw new ArgumentOutOfRangeException(nameof(MaxInputBytes), value, "The limit must be positive.");
            HasAssignedMaxInputBytes = true;
        }
    }

    private long _maxInputBytes = 256L * 1024 * 1024;
    internal bool HasAssignedMaxInputBytes { get; set; }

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

    // One bit for each limit the caller assigned, also when the value equals the default. Clones keep it.
    private int _assigned;

    private void Assign<T>(ref T field, T value, int bit) {
        field = value;
        _assigned |= 1 << bit;
    }

    /// <summary>Replaces every size and count limit the caller did not assign with the untrusted one.</summary>
    internal void TightenUnassigned() {
        RtfReadLimits tight = CreateUntrusted();
        if ((_assigned & (1 << 0)) == 0) MaxInputCharacters = tight.MaxInputCharacters;
        if ((_assigned & (1 << 1)) == 0) MaxTokens = tight.MaxTokens;
        if ((_assigned & (1 << 2)) == 0) MaxGroups = tight.MaxGroups;
        if ((_assigned & (1 << 3)) == 0) MaxTextCharacters = tight.MaxTextCharacters;
        if ((_assigned & (1 << 4)) == 0) MaxBinaryPayloadBytes = tight.MaxBinaryPayloadBytes;
        if ((_assigned & (1 << 5)) == 0) MaxTotalBinaryBytes = tight.MaxTotalBinaryBytes;
        if ((_assigned & (1 << 6)) == 0) MaxImages = tight.MaxImages;
        if ((_assigned & (1 << 7)) == 0) MaxImageBytes = tight.MaxImageBytes;
        if ((_assigned & (1 << 8)) == 0) MaxTotalImageBytes = tight.MaxTotalImageBytes;
        if ((_assigned & (1 << 9)) == 0) MaxObjects = tight.MaxObjects;
        if ((_assigned & (1 << 10)) == 0) MaxObjectBytes = tight.MaxObjectBytes;
        if ((_assigned & (1 << 11)) == 0) MaxTotalObjectBytes = tight.MaxTotalObjectBytes;
        if ((_assigned & (1 << 12)) == 0) MaxSemanticBlocks = tight.MaxSemanticBlocks;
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
    public int? MaxInputCharacters { get => _maxInputCharacters; set => Assign(ref _maxInputCharacters, value, 0); }
    private int? _maxInputCharacters = 256 * 1024 * 1024;

    /// <summary>Maximum number of tokenizer output tokens, including the end-of-file token.</summary>
    public int? MaxTokens { get => _maxTokens; set => Assign(ref _maxTokens, value, 1); }
    private int? _maxTokens = 32_000_000;

    /// <summary>Maximum number of source groups.</summary>
    public int? MaxGroups { get => _maxGroups; set => Assign(ref _maxGroups, value, 2); }
    private int? _maxGroups = 8_000_000;

    /// <summary>Maximum total number of source text characters represented by text tokens.</summary>
    public long? MaxTextCharacters { get => _maxTextCharacters; set => Assign(ref _maxTextCharacters, value, 3); }
    private long? _maxTextCharacters = 256L * 1024 * 1024;

    /// <summary>Maximum bytes in one <c>\bin</c> payload.</summary>
    public int? MaxBinaryPayloadBytes { get => _maxBinaryPayloadBytes; set => Assign(ref _maxBinaryPayloadBytes, value, 4); }
    private int? _maxBinaryPayloadBytes = 64 * 1024 * 1024;

    /// <summary>Maximum total bytes across <c>\bin</c> payloads.</summary>
    public long? MaxTotalBinaryBytes { get => _maxTotalBinaryBytes; set => Assign(ref _maxTotalBinaryBytes, value, 5); }
    private long? _maxTotalBinaryBytes = 256L * 1024 * 1024;

    /// <summary>Maximum number of semantic images.</summary>
    public int? MaxImages { get => _maxImages; set => Assign(ref _maxImages, value, 6); }
    private int? _maxImages = 10_000;

    /// <summary>Maximum decoded bytes in one semantic image.</summary>
    public int? MaxImageBytes { get => _maxImageBytes; set => Assign(ref _maxImageBytes, value, 7); }
    private int? _maxImageBytes = 64 * 1024 * 1024;

    /// <summary>Maximum decoded bytes across semantic images.</summary>
    public long? MaxTotalImageBytes { get => _maxTotalImageBytes; set => Assign(ref _maxTotalImageBytes, value, 8); }
    private long? _maxTotalImageBytes = 256L * 1024 * 1024;

    /// <summary>Maximum number of semantic embedded or linked objects.</summary>
    public int? MaxObjects { get => _maxObjects; set => Assign(ref _maxObjects, value, 9); }
    private int? _maxObjects = 1_000;

    /// <summary>Maximum decoded bytes in one semantic object.</summary>
    public int? MaxObjectBytes { get => _maxObjectBytes; set => Assign(ref _maxObjectBytes, value, 10); }
    private int? _maxObjectBytes = 64 * 1024 * 1024;

    /// <summary>Maximum decoded bytes across semantic objects.</summary>
    public long? MaxTotalObjectBytes { get => _maxTotalObjectBytes; set => Assign(ref _maxTotalObjectBytes, value, 11); }
    private long? _maxTotalObjectBytes = 256L * 1024 * 1024;

    /// <summary>Maximum number of semantic document blocks produced by binding.</summary>
    public int? MaxSemanticBlocks { get => _maxSemanticBlocks; set => Assign(ref _maxSemanticBlocks, value, 12); }
    private int? _maxSemanticBlocks = 5_000_000;

    /// <summary>Returns an independent copy of these limits.</summary>
    public RtfReadLimits Clone() => (RtfReadLimits)MemberwiseClone();
}
