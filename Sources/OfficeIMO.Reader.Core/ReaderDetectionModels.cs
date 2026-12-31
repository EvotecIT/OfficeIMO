namespace OfficeIMO.Reader;

/// <summary>
/// Controls how Reader combines extension and content evidence.
/// </summary>
public enum ReaderDetectionMode {
    /// <summary>Use only the source name or path extension.</summary>
    ExtensionOnly = 0,

    /// <summary>
    /// Inspect content only when the extension does not identify a supported kind. Reading a file with a text extension, such as .txt
    /// or .csv, also checks its first bytes, and a binary document is read as what it is.
    /// </summary>
    ContentWhenUnknown = 1,

    /// <summary>Inspect content and prefer medium- or high-confidence content evidence.</summary>
    PreferContent = 2
}

/// <summary>
/// Confidence assigned to a detection result.
/// </summary>
public enum ReaderDetectionConfidence {
    /// <summary>No usable evidence was found.</summary>
    None = 0,

    /// <summary>Weak or ambiguous evidence, such as mostly textual bytes.</summary>
    Low = 1,

    /// <summary>Useful structural evidence, such as an extension or leading text token.</summary>
    Medium = 2,

    /// <summary>Strong signature or container evidence.</summary>
    High = 3
}

/// <summary>
/// Bounds and policy for content detection.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderDetectionOptions {
    /// <summary>
    /// Detection policy. Standalone detection defaults to <see cref="ReaderDetectionMode.PreferContent"/>.
    /// </summary>
    public ReaderDetectionMode Mode { get; set; } = ReaderDetectionMode.PreferContent;

    /// <summary>
    /// Maximum prefix bytes inspected for signatures and text markers. Default: 64 KiB.
    /// </summary>
    public int MaxProbeBytes { get; set; } = 64 * 1024;

    /// <summary>
    /// Maximum archive entries inspected while classifying ZIP-based formats. Default: 512.
    /// </summary>
    public int MaxContainerEntries { get; set; } = 512;

    /// <summary>
    /// When true, inspect seekable ZIP containers for Office, Visio, and EPUB package markers. Default: true.
    /// </summary>
    public bool InspectContainers { get; set; } = true;
}

/// <summary>
/// Structured extension and content detection result.
/// </summary>
public sealed class ReaderDetectionResult {
    /// <summary>Source name or path used for extension evidence.</summary>
    public string SourceName { get; init; } = string.Empty;

    /// <summary>Normalized source extension, or an empty string.</summary>
    public string Extension { get; init; } = string.Empty;

    /// <summary>Kind inferred from the extension and active handler registry.</summary>
    [System.Text.Json.Serialization.JsonInclude]
    public ReaderInputKind ExtensionKind { get; internal set; } = ReaderInputKind.Unknown;

    /// <summary>Kind inferred from content.</summary>
    [System.Text.Json.Serialization.JsonInclude]
    public ReaderInputKind ContentKind { get; internal set; } = ReaderInputKind.Unknown;

    /// <summary>Confidence in extension evidence.</summary>
    [System.Text.Json.Serialization.JsonInclude]
    public ReaderDetectionConfidence ExtensionConfidence { get; internal set; }

    /// <summary>Confidence in content evidence.</summary>
    [System.Text.Json.Serialization.JsonInclude]
    public ReaderDetectionConfidence ContentConfidence { get; internal set; }

    /// <summary>Effective kind selected by the requested detection mode.</summary>
    [System.Text.Json.Serialization.JsonInclude]
    public ReaderInputKind Kind { get; internal set; } = ReaderInputKind.Unknown;

    /// <summary>Confidence in the effective kind.</summary>
    [System.Text.Json.Serialization.JsonInclude]
    public ReaderDetectionConfidence Confidence { get; internal set; }

    /// <summary>Detected media type when known.</summary>
    [System.Text.Json.Serialization.JsonInclude]
    public string? MediaType { get; internal set; }

    /// <summary>True when content bytes were inspected.</summary>
    [System.Text.Json.Serialization.JsonInclude]
    public bool ContentInspected { get; internal set; }

    /// <summary>True when a ZIP container was structurally inspected.</summary>
    [System.Text.Json.Serialization.JsonInclude]
    public bool ContainerInspected { get; internal set; }

    /// <summary>Number of prefix bytes inspected.</summary>
    public int InspectedBytes { get; init; }

    /// <summary>
    /// True when bounded content inspection found encryption that requires a password or key before the content can be
    /// read: an encrypted Office package, an OpenDocument package whose manifest declares encrypted entries, a PDF with an
    /// encryption dictionary, a ZIP archive with encrypted entries, or a legacy Word, Excel or PowerPoint file that marks
    /// itself encrypted. The file is not opened or decrypted. False means
    /// detection saw no encryption, not that the input is known to be unencrypted.
    /// </summary>
    /// <remarks>
    /// An <c>encryption:</c> evidence token names the signal. An encrypted Office package keeps its format only in the
    /// encrypted payload, so its kind comes from a matching Word, Excel or PowerPoint extension.
    /// </remarks>
    public bool IsEncrypted { get; init; }

    /// <summary>Extension that owns a format recognized from content when the kind alone does not name its handler.</summary>
    internal string? ContentExtension { get; init; }

    /// <summary>Stable evidence tokens explaining the result.</summary>
    [System.Text.Json.Serialization.JsonInclude]
    public IReadOnlyList<string> Evidence { get; internal set; } = Array.Empty<string>();

    /// <summary>
    /// True when medium- or high-confidence content evidence disagrees with a known extension kind.
    /// </summary>
    public bool IsMismatch =>
        ExtensionKind != ReaderInputKind.Unknown &&
        (ContentKind != ReaderInputKind.Unknown || ContentExtension != null) &&
        ExtensionKind != ContentKind &&
        ContentInspected &&
        ContentConfidence >= ReaderDetectionConfidence.Medium;
}
