namespace OfficeIMO.Reader.Rtf;

/// <summary>
/// Options for RTF ingestion through the OfficeIMO.Reader adapter.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderRtfOptions {
    /// <summary>Creates bounded Reader RTF options.</summary>
    public ReaderRtfOptions() { }

    /// <summary>
    /// Creates the default RTF reader profile.
    /// </summary>
    public static ReaderRtfOptions CreateOfficeIMOProfile() => new ReaderRtfOptions();

    /// <summary>Creates an explicitly trusted compatibility profile without core resource ceilings.</summary>
    public static ReaderRtfOptions CreateTrustedProfile() => new ReaderRtfOptions {
        LoadOptions = new OfficeIMO.Rtf.RtfLoadOptions()
    };

    /// <summary>
    /// Options passed to the shared RTF parser and semantic binder.
    /// </summary>
    public RtfLoadOptions? LoadOptions {
        get {
            if (_loadOptions == null) {
                _loadOptions = new RtfLoadOptions();
                _createdByReading = true;
            }
            return _loadOptions;
        }
        set {
            _loadOptions = value;
            _createdByReading = false;
        }
    }

    private RtfLoadOptions? _loadOptions;
    // Reading the property only creates the defaults, so safe ingestion still tightens the limits the caller did not assign.
    private bool _createdByReading;

    /// <summary>The options to read with: a copy of the caller's, or the defaults for ordinary or safe ingestion.</summary>
    internal RtfLoadOptions ResolveLoadOptions(bool strict) {
        if (_loadOptions == null) return strict ? RtfLoadOptions.UntrustedDefaults : new RtfLoadOptions();
        RtfLoadOptions result = CloneReadOptions(_loadOptions)!;
        if (strict && _createdByReading) {
            if (!result.HasAssignedMaxInputBytes) result.MaxInputBytes = RtfLoadOptions.UntrustedDefaults.MaxInputBytes;
            result.Limits.TightenUnassigned();
        }
        return result;
    }

    /// <summary>
    /// When true, emits one or more chunks per top-level RTF block. Default: true.
    /// </summary>
    public bool ChunkByBlock { get; set; } = true;

    /// <summary>
    /// When true, includes parsed header and footer text after body blocks.
    /// </summary>
    public bool IncludeHeadersAndFooters { get; set; } = true;

    /// <summary>
    /// When true, includes detached note text after body blocks.
    /// </summary>
    public bool IncludeNotes { get; set; } = true;

    /// <summary>
    /// When true, emits deterministic placeholders for images that appear as top-level blocks.
    /// </summary>
    public bool IncludeImagePlaceholders { get; set; } = true;

    /// <summary>
    /// When true, maps RTF parser and binder diagnostics into chunk warnings.
    /// </summary>
    public bool IncludeDiagnostics { get; set; } = true;

    /// <summary>
    /// When true, reconstructs page membership from explicit page and section breaks.
    /// Automatic text overflow is not calculated. Default: false.
    /// </summary>
    public bool IncludePageLocations { get; set; }

    internal RtfConversionReport Report { get; } = new RtfConversionReport();

    /// <summary>
    /// Creates a defensive copy for handler registration reuse.
    /// </summary>
    public ReaderRtfOptions Clone() => new ReaderRtfOptions {
        LoadOptions = CloneReadOptions(_loadOptions),
        _createdByReading = _createdByReading,
        ChunkByBlock = ChunkByBlock,
        IncludeHeadersAndFooters = IncludeHeadersAndFooters,
        IncludeNotes = IncludeNotes,
        IncludeImagePlaceholders = IncludeImagePlaceholders,
        IncludeDiagnostics = IncludeDiagnostics,
        IncludePageLocations = IncludePageLocations
    };

    internal static RtfLoadOptions? CloneReadOptions(RtfLoadOptions? options) {
        if (options is null) return null;

        return new RtfLoadOptions {
            DeferBinaryPayloads = options.DeferBinaryPayloads,
            Limits = (options.Limits ?? throw new ArgumentNullException(nameof(options.Limits))).Clone(),
            MaxInputBytes = options.MaxInputBytes,
            HasAssignedMaxInputBytes = options.HasAssignedMaxInputBytes,
            ReadEmbeddedObjects = options.ReadEmbeddedObjects,
            ReadFileReferences = options.ReadFileReferences,
            HyperlinkPolicy = options.HyperlinkPolicy,
            WarnOnUnsupportedDestinations = options.WarnOnUnsupportedDestinations,
            WarnOnUnsupportedCodePages = options.WarnOnUnsupportedCodePages,
            Encoding = options.Encoding
        };
    }
}
