using OfficeIMO.Core.Internal;

namespace OfficeIMO.Epub;

/// <summary>
/// Represents extracted EPUB content.
/// </summary>
public sealed partial class EpubDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Epub;

    /// <summary>Completes the document lifetime. The in-memory model holds no open input stream.</summary>
    public void Dispose() { }

    internal EpubDocument() { }

    // The package this publication was read from and the options that read it, for operations that need every entry.
    private byte[]? _packageBytes;
    private EpubLoadOptions? _loadOptions;

    internal EpubDocument AttachPackage(byte[] packageBytes, EpubLoadOptions loadOptions) {
        _packageBytes = packageBytes;
        _loadOptions = loadOptions;
        return this;
    }

    /// <summary>Loads an EPUB document from a file.</summary>
    public static EpubDocument Load(string path, EpubLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Epub, options?.OnReport, () => EpubReader.Read(path, options, cancellationToken), static document => document.Diagnostics.Select(d => new OfficeDiagnostic(d.Code, d.Severity, d.Message, d.Path)));

    /// <summary>Loads an EPUB document from a caller-owned stream.</summary>
    public static EpubDocument Load(Stream stream, EpubLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Epub, options?.OnReport, () => EpubReader.Read(stream, options, cancellationToken), static document => document.Diagnostics.Select(d => new OfficeDiagnostic(d.Code, d.Severity, d.Message, d.Path)));

    /// <summary>Asynchronously loads an EPUB document from a file.</summary>
    public static async Task<EpubDocument> LoadAsync(
        string path,
        EpubLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = new FileStream(
            path,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite | FileShare.Delete,
            81920,
            true);
        return await LoadAsync(stream, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously loads an EPUB document from a caller-owned stream.</summary>
    public static Task<EpubDocument> LoadAsync(
        Stream stream,
        EpubLoadOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.Epub, options?.OnReport, async () => {
        return await EpubReader.ReadAsync(stream, options, cancellationToken).ConfigureAwait(false);
    }, static document => document.Diagnostics.Select(d => new OfficeDiagnostic(d.Code, d.Severity, d.Message, d.Path)));

    /// <summary>
    /// Best-effort document title.
    /// </summary>
    public string? Title { get; internal set; }

    /// <summary>
    /// Package identifier from OPF metadata when available.
    /// </summary>
    public string? Identifier { get; internal set; }

    /// <summary>
    /// Primary language from OPF metadata when available.
    /// </summary>
    public string? Language { get; internal set; }

    /// <summary>
    /// Creator/author from OPF metadata when available.
    /// </summary>
    public string? Creator { get; internal set; }

    /// <summary>
    /// Internal path to the OPF package document when discovered.
    /// </summary>
    public string? OpfPath { get; internal set; }

    /// <summary>Version declared by the OPF package element.</summary>
    public string? PackageVersion { get; internal set; }

    /// <summary>ID of the dc:identifier selected by the package unique-identifier attribute.</summary>
    public string? UniqueIdentifierId { get; internal set; }

    /// <summary>Globally declared rendition layout, or null when the package uses the default.</summary>
    public EpubRenditionLayout? RenditionLayout { get; internal set; }

    /// <summary>Whether the package globally declares a pre-paginated fixed layout.</summary>
    public bool IsFixedLayout => RenditionLayout == EpubRenditionLayout.PrePaginated;

    /// <summary>Ordered rootfile declarations from META-INF/container.xml.</summary>
    public IReadOnlyList<EpubRootfile> Rootfiles { get; internal set; } = Array.Empty<EpubRootfile>();

    /// <summary>Ordered OPF metadata declarations, including EPUB 3 refinements and EPUB 2 metadata.</summary>
    public IReadOnlyList<EpubMetadataEntry> Metadata { get; internal set; } = Array.Empty<EpubMetadataEntry>();

    /// <summary>Hierarchical EPUB table of contents.</summary>
    public IReadOnlyList<EpubNavigationItem> TableOfContents { get; internal set; } = Array.Empty<EpubNavigationItem>();

    /// <summary>EPUB page-list navigation items.</summary>
    public IReadOnlyList<EpubNavigationItem> PageList { get; internal set; } = Array.Empty<EpubNavigationItem>();

    /// <summary>EPUB landmarks or EPUB 2 guide references.</summary>
    public IReadOnlyList<EpubNavigationItem> Landmarks { get; internal set; } = Array.Empty<EpubNavigationItem>();

    /// <summary>
    /// Extracted chapters.
    /// </summary>
    public IReadOnlyList<EpubChapter> Chapters { get; internal set; } = Array.Empty<EpubChapter>();

    /// <summary>Chapter extraction counts and completeness under the selected reading policy.</summary>
    public EpubReadSummary ReadSummary { get; internal set; } = new EpubReadSummary();

    /// <summary>
    /// OPF manifest resources in deterministic package order.
    /// </summary>
    public IReadOnlyList<EpubResource> Resources { get; internal set; } = Array.Empty<EpubResource>();

    /// <summary>Encrypted or obfuscated resources declared by META-INF/encryption.xml.</summary>
    public IReadOnlyList<EpubEncryptionInfo> Encryption { get; internal set; } = Array.Empty<EpubEncryptionInfo>();

    /// <summary>Whether the container declares any encrypted or obfuscated resources.</summary>
    public bool HasEncryptedResources => Encryption.Count > 0;

    /// <summary>Whether one or more resources require unsupported decryption.</summary>
    public bool RequiresDecryption => Encryption.Any(static item => item.RequiresDecryption);

    /// <summary>Structural information about META-INF/signatures.xml, when present.</summary>
    public EpubSignatureInfo Signatures { get; internal set; } = EpubSignatureInfo.NotPresent;

    /// <summary>Whether the EPUB container carries a signatures.xml document.</summary>
    public bool HasSignatures => Signatures.IsPresent;

    /// <summary>Structured non-fatal diagnostics encountered during extraction.</summary>
    public IReadOnlyList<EpubDiagnostic> Diagnostics { get; internal set; } = Array.Empty<EpubDiagnostic>();

    /// <summary>
    /// Non-fatal warnings encountered during extraction.
    /// </summary>
    public IReadOnlyList<string> Warnings { get; internal set; } = Array.Empty<string>();
}
