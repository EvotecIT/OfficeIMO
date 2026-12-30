namespace OfficeIMO.Epub;

/// <summary>The package generation used for newly authored publications.</summary>
public enum EpubVersion {
    /// <summary>EPUB 2.0.1 package and NCX navigation.</summary>
    Epub2,
    /// <summary>EPUB 3 package and XHTML navigation.</summary>
    Epub3
}

/// <summary>Title, language, identity, package generation and retention limits for <see cref="EpubPublication.Create(EpubPublicationCreateOptions?)"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EpubPublicationCreateOptions {
    private EpubPublicationLoadOptions _limits = new EpubPublicationLoadOptions();

    /// <summary>The publication title written to <c>dc:title</c>. Defaults to <c>Untitled</c>.</summary>
    public string Title { get; set; } = "Untitled";

    /// <summary>The BCP 47 language tag written to <c>dc:language</c> and <c>xml:lang</c>. Defaults to <c>en</c>.</summary>
    public string Language { get; set; } = "en";

    /// <summary>The unique identifier written to <c>dc:identifier</c>, or null to generate a <c>urn:uuid:</c> value.</summary>
    public string? Identifier { get; set; }

    /// <summary>The package generation to write. Defaults to <see cref="EpubVersion.Epub3"/>.</summary>
    public EpubVersion Version { get; set; } = EpubVersion.Epub3;

    /// <summary>Bounds on the package retained for editing; the same limits a loaded publication uses. Never null.</summary>
    public EpubPublicationLoadOptions Limits {
        get => _limits;
        set => _limits = value ?? throw new ArgumentNullException(nameof(value));
    }
}

/// <summary>Bounds the complete package retained for editing, independently of chapter extraction.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EpubPublicationLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Maximum compressed input bytes.</summary>
    public long MaxInputBytes { get; set; } = 512L * 1024 * 1024;
    /// <summary>Maximum total expanded bytes retained, including unknown entries and current selected package XML.</summary>
    public long MaxExpandedBytes { get; set; } = 1024L * 1024 * 1024;
    /// <summary>Maximum individual entry bytes.</summary>
    public long MaxEntryBytes { get; set; } = 64L * 1024 * 1024;
    /// <summary>Maximum package/container XML bytes, also enforced on edits to the selected package.</summary>
    public long MaxMetadataBytes { get; set; } = 32L * 1024 * 1024;
    /// <summary>Maximum ZIP entries, including directories and the selected package XML; also enforced when adding resources.</summary>
    public int MaxEntries { get; set; } = 100_000;
}

/// <summary>Bounds serialized output and controls explicit signature invalidation.</summary>
/// <remarks>
/// The report lists the caller's own edits (removed entries, a replaced cover image, an invalidated signature removed under
/// <see cref="RemoveInvalidatedSignatures"/>) as information. <see cref="OfficeOutputOptions.LossPolicy"/> keeps the
/// <see cref="OfficeLossPolicy.Report"/> default; <see cref="OfficeLossPolicy.Fail"/> throws when content is left out without being asked for.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves. <see cref="OfficeOutputOptions.MaxOutputBytes"/> bounds the
/// compressed package and defaults to 512 MiB here. EPUB packages are not culture-formatted and saves report no progress, so
/// <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EpubSaveOptions : OfficeOutputOptions {
    /// <summary>Default compressed output limit for EPUB packages.</summary>
    public static long DefaultEpubMaxOutputBytes => 512L * 1024 * 1024;

    /// <summary>Creates options with the EPUB output bounds.</summary>
    public EpubSaveOptions() {
        MaxOutputBytes = DefaultEpubMaxOutputBytes;
    }

    /// <summary>Reader-specific output or offline review. Standard preserves the existing write behavior.</summary>
    public EpubReaderProfile ReaderProfile { get; set; }
    /// <summary>Convert supported raster pixels to grayscale when writing an e-ink preset.</summary>
    public bool GrayscaleImages { get; set; }

    internal const string KoboExtension = ".kepub.epub";

    /// <summary>Checks that a named output uses the suffix required by its reader profile.</summary>
    public static void ValidateReaderOutputPath(string path, EpubReaderProfile profile, bool grayscaleImages = false) {
        ValidateReaderSettings(profile, grayscaleImages);
        bool koboName = path.EndsWith(KoboExtension, StringComparison.OrdinalIgnoreCase);
        if (profile == EpubReaderProfile.Kobo && !koboName)
            throw new ArgumentException("Kobo output requires a .kepub.epub filename.", nameof(path));
    }

    internal static void ValidateReaderSettings(EpubReaderProfile profile, bool grayscale) {
        if (!Enum.IsDefined(typeof(EpubReaderProfile), profile))
            throw new ArgumentOutOfRangeException(nameof(profile));
        if (grayscale && profile is not (EpubReaderProfile.EInkCompact or EpubReaderProfile.EInkLarge))
            throw new ArgumentException("Grayscale images require an e-ink reader profile.", nameof(grayscale));
    }

    /// <summary>Deflates ordinary entries when true. The leading mimetype entry is always stored.</summary>
    public bool CompressEntries { get; set; } = true;
    /// <summary>Maximum total expanded output bytes.</summary>
    public long MaxExpandedBytes { get; set; } = 1024L * 1024 * 1024;
    /// <summary>Maximum number of output entries.</summary>
    public int MaxEntries { get; set; } = 100_000;
    /// <summary>Explicitly permits removing META-INF/signatures.xml when edits invalidate it.</summary>
    public bool RemoveInvalidatedSignatures { get; set; }
    /// <summary>Applies IDPF obfuscation to clear local manifest fonts. Existing obfuscated fonts keep their algorithm.</summary>
    public bool ObfuscateFonts { get; set; }
    /// <summary>Optional UTC modification time. Otherwise a stable time is captured when edits begin.</summary>
    public DateTimeOffset? ModifiedAt { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public EpubSaveOptions Clone() => (EpubSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (EpubSaveOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        ValidateReaderSettings(ReaderProfile, GrayscaleImages);
        if (MaxExpandedBytes < 1) throw new ArgumentOutOfRangeException(nameof(MaxExpandedBytes), MaxExpandedBytes, "MaxExpandedBytes must be positive.");
        if (MaxEntries < 1) throw new ArgumentOutOfRangeException(nameof(MaxEntries), MaxEntries, "MaxEntries must be positive.");
        RejectCulture("EPUB");
        if (Progress != null) throw new ArgumentException("EPUB saves report no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy one write works on.</summary>
    internal static EpubSaveOptions Snapshot(EpubSaveOptions? options) {
        EpubSaveOptions copy = options?.Clone() ?? new EpubSaveOptions();
        copy.Validate();
        return copy;
    }
}

/// <summary>Preservation and omission evidence for one writer operation; this is not a conformance certificate.</summary>
public sealed class EpubSaveReport : OfficeConversionReport {
    internal EpubSaveReport(bool usedOriginal, IReadOnlyCollection<string> preserved, IReadOnlyCollection<string> regenerated, IEnumerable<string> removed,
        IEnumerable<OfficeDiagnostic> diagnostics, IReadOnlyDictionary<string, string>? renamed = null, IReadOnlyDictionary<string, string>? merged = null,
        EpubReaderProfile readerProfile = EpubReaderProfile.Standard, EpubPreflightReport? readerPreflight = null)
        : base("EPUB", "EPUB", preserved.Count + regenerated.Count, TimeSpan.Zero) {
        ReaderProfile = readerProfile;
        ReaderPreflight = readerPreflight;
        UsedOriginalPackage = usedOriginal;
        PreservedEntries = Array.AsReadOnly(preserved.ToArray());
        RegeneratedEntries = Array.AsReadOnly(regenerated.ToArray());
        RemovedEntries = Array.AsReadOnly(removed.ToArray());
        FidelityDiagnostics = Array.AsReadOnly(diagnostics.ToArray());
        RenamedEntries = new System.Collections.ObjectModel.ReadOnlyDictionary<string, string>((renamed ?? new Dictionary<string, string>()).ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.Ordinal));
        MergedEntries = new System.Collections.ObjectModel.ReadOnlyDictionary<string, string>((merged ?? new Dictionary<string, string>()).ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.Ordinal));
    }
    /// <summary>The selected reader profile.</summary>
    public EpubReaderProfile ReaderProfile { get; }
    /// <summary>Offline compatibility checks when the selected profile runs preflight.</summary>
    public EpubPreflightReport? ReaderPreflight { get; }
    /// <summary>Whether the exact original compressed package was returned.</summary>
    public bool UsedOriginalPackage { get; }
    /// <summary>Entry payloads retained without byte changes.</summary>
    public IReadOnlyList<string> PreservedEntries { get; }
    /// <summary>Entry payloads created or changed by authoring or serialization.</summary>
    public IReadOnlyList<string> RegeneratedEntries { get; }
    /// <summary>Original paths absent from output, including renamed entries, explicit removal and signature policy.</summary>
    public IReadOnlyList<string> RemovedEntries { get; }
    /// <summary>Original entry paths moved to current paths by resource renaming, rather than omitted.</summary>
    public IReadOnlyDictionary<string, string> RenamedEntries { get; }
    /// <summary>Original resource paths whose content was consolidated into current paths by chapter merging.</summary>
    public IReadOnlyDictionary<string, string> MergedEntries { get; }
    /// <inheritdoc />
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics { get; }
    /// <inheritdoc />
    public override bool HasLoss => FidelityDiagnostics.Any(item => item.LossKind != OfficeConversionLossKind.None);
    /// <inheritdoc />
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("EPUB writing reported content loss.", this);
}

/// <summary>Serialized EPUB bytes and their operation-level preservation report.</summary>
internal sealed class EpubWriteResult : OfficeConversionResult<byte[]> {
    /// <summary>Gets the typed conversion report.</summary>
    public new EpubSaveReport Report => (EpubSaveReport)base.Report;

    internal EpubWriteResult(byte[] bytes, EpubSaveReport report) : base(bytes, report) { }
    /// <summary>Complete serialized artifact.</summary>
    public byte[] Bytes => Value;
}
