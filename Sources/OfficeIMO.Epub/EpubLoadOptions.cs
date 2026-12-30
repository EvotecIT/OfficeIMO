namespace OfficeIMO.Epub;

/// <summary>
/// Controls EPUB extraction behavior.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class EpubLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Maximum compressed EPUB package size read from a file or stream.</summary>
    public long MaxInputBytes { get; set; } = 512L * 1024 * 1024;

    /// <summary>Maximum number of ZIP entries indexed from the container.</summary>
    public int MaxArchiveEntries { get => _maxArchiveEntries ?? (StrictDefaults ? 10_000 : 100_000); set => _maxArchiveEntries = value; }

    /// <summary>Maximum combined uncompressed size declared by ZIP entries.</summary>
    public long MaxTotalUncompressedBytes { get; set; } = 4L * 1024 * 1024 * 1024;

    /// <summary>Maximum size of container, OPF, navigation, NCX, or encryption XML read into memory.</summary>
    public long MaxPackageMetadataBytes { get => _maxPackageMetadataBytes ?? (StrictDefaults ? 4L * 1024 * 1024 : 32L * 1024 * 1024); set => _maxPackageMetadataBytes = value; }

    /// <summary>Maximum number of ordered OPF metadata declarations retained.</summary>
    public int MaxMetadataItems { get; set; } = 4_096;

    /// <summary>Maximum combined number of table-of-contents, page-list, and landmark items retained.</summary>
    public int MaxNavigationItems { get => _maxNavigationItems ?? (StrictDefaults ? 10_000 : 100_000); set => _maxNavigationItems = value; }

    /// <summary>Maximum retained navigation nesting depth.</summary>
    public int MaxNavigationDepth { get; set; } = 64;

    /// <summary>
    /// Maximum number of chapter entries to emit.
    /// </summary>
    public int MaxChapters { get => _maxChapters ?? (StrictDefaults ? 500 : 100_000); set => _maxChapters = value; }

    /// <summary>
    /// Optional maximum chapter size in bytes. With <see cref="IncludeRawHtml"/> it also bounds repeated markup: when the
    /// spine lists a chapter more than twice, the third and later positions of all chapters together stay within it.
    /// </summary>
    public long? MaxChapterBytes {
        get => _hasMaxChapterBytes ? _maxChapterBytes : (StrictDefaults ? 4L : 64L) * 1024 * 1024;
        set {
            _maxChapterBytes = value;
            _hasMaxChapterBytes = true;
        }
    }

    /// <summary>Maximum combined extracted chapter text length in UTF-16 characters.</summary>
    public long MaxTotalTextCharacters { get => _maxTotalTextCharacters ?? (StrictDefaults ? 32L * 1024 * 1024 : 128L * 1024 * 1024); set => _maxTotalTextCharacters = value; }

    /// <summary>
    /// Maximum combined uncompressed bytes of raw chapter HTML retained in memory.
    /// </summary>
    public long MaxTotalRawHtmlBytes { get => _maxTotalRawHtmlBytes ?? (StrictDefaults ? 64L * 1024 * 1024 : 256L * 1024 * 1024); set => _maxTotalRawHtmlBytes = value; }

    /// <summary>
    /// When true, includes raw HTML per chapter.
    /// </summary>
    public bool IncludeRawHtml { get; set; }

    /// <summary>
    /// When true, includes bounded manifest resource payloads.
    /// </summary>
    public bool IncludeResourceData { get; set; }

    internal Func<string, string?, bool>? ResourceDataFilter { get; set; }

    /// <summary>Maximum number of manifest resources returned.</summary>
    public int MaxResources { get => _maxResources ?? (StrictDefaults ? 2_000 : 100_000); set => _maxResources = value; }

    /// <summary>Maximum payload size for one manifest resource.</summary>
    public long MaxResourceBytes { get => _maxResourceBytes ?? (StrictDefaults ? 8L * 1024 * 1024 : 64L * 1024 * 1024); set => _maxResourceBytes = value; }

    /// <summary>Maximum combined payload size returned for manifest resources.</summary>
    public long MaxTotalResourceBytes { get => _maxTotalResourceBytes ?? (StrictDefaults ? 64L * 1024 * 1024 : 512L * 1024 * 1024); set => _maxTotalResourceBytes = value; }

    /// <summary>Whether limits the caller left unset take the tight values for reading an uploaded book.</summary>
    internal bool StrictDefaults { get; set; }

    /// <summary>A copy that keeps which limits the caller left unset.</summary>
    internal EpubLoadOptions Copy() => (EpubLoadOptions)MemberwiseClone();

    private int? _maxArchiveEntries;
    private long? _maxPackageMetadataBytes;
    private int? _maxNavigationItems;
    private int? _maxChapters;
    private long? _maxTotalTextCharacters;
    private long? _maxTotalRawHtmlBytes;
    private int? _maxResources;
    private long? _maxResourceBytes;
    private long? _maxTotalResourceBytes;
    private long? _maxChapterBytes;
    private bool _hasMaxChapterBytes;

    /// <summary>
    /// When true, chapter order is deterministic by internal path.
    /// </summary>
    public bool DeterministicOrder { get; set; } = true;

    /// <summary>
    /// When true, OPF spine ordering is preferred over archive path order.
    /// </summary>
    public bool PreferSpineOrder { get; set; } = true;

    /// <summary>
    /// When false, non-linear OPF spine items are skipped.
    /// </summary>
    public bool IncludeNonLinearSpineItems { get; set; } = true;

    /// <summary>
    /// When true, falls back to scanning XHTML/HTML entries when OPF/spine discovery fails.
    /// </summary>
    public bool FallbackToHtmlScan { get; set; } = true;
}
