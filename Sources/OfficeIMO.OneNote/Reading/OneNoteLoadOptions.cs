namespace OfficeIMO.OneNote;

/// <summary>
/// Safety and compatibility limits applied while reading OneNote artifacts.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Default maximum input size: 512 MiB.</summary>
    public static long DefaultMaxInputBytes => 512L * 1024L * 1024L;

    /// <summary>Maximum number of file-node-list fragments followed from one file.</summary>
    public static int DefaultMaxFileNodeListFragments => 100_000;

    /// <summary>Maximum number of file nodes retained from one revision store.</summary>
    public static int DefaultMaxFileNodes => 2_000_000;

    /// <summary>Maximum number of transaction-log fragments followed from one revision store.</summary>
    public static int DefaultMaxTransactionLogFragments => 100_000;

    /// <summary>Maximum number of transaction entries inspected from one revision store.</summary>
    public static int DefaultMaxTransactionEntries => 4_000_000;

    /// <summary>Maximum number of object declarations retained from one file.</summary>
    public static int DefaultMaxObjects => 1_000_000;

    /// <summary>Maximum number of properties retained for one object.</summary>
    public static int DefaultMaxPropertiesPerObject => 65_536;

    /// <summary>Maximum nesting depth for child property sets.</summary>
    public static int DefaultMaxPropertySetDepth => 128;

    /// <summary>Maximum number of distinct page object-space references traversed from one section.</summary>
    public static int DefaultMaxPageGraphNodes => 100_000;

    /// <summary>Maximum nesting depth across conflict and version-history page relationships.</summary>
    public static int DefaultMaxPageRelationshipDepth => 128;

    /// <summary>Maximum decoded coordinate and pressure values retained for one native ink path.</summary>
    public static int DefaultMaxInkPathValues => 1_000_000;

    /// <summary>Maximum bytes retained for one embedded asset.</summary>
    public static long DefaultMaxAssetBytes => 64L * 1024L * 1024L;

    /// <summary>Maximum bytes retained across embedded assets.</summary>
    public static long DefaultMaxTotalAssetBytes => 256L * 1024L * 1024L;

    /// <summary>Maximum MS-FSSHTTPB stream objects decoded from one package.</summary>
    public static int DefaultMaxStreamObjects => 2_000_000;

    /// <summary>Maximum nesting depth of compound MS-FSSHTTPB stream objects.</summary>
    public static int DefaultMaxStreamObjectDepth => 256;

    /// <summary>Default maximum nested section-group depth.</summary>
    public const int DefaultMaxSectionGroupDepth = 32;

    /// <summary>Maximum input size when the source length is available.</summary>
    public long MaxInputBytes { get; set; } = DefaultMaxInputBytes;

    /// <summary>Maximum file-node-list fragments followed while resolving a revision store.</summary>
    public int MaxFileNodeListFragments { get; set; } = DefaultMaxFileNodeListFragments;

    /// <summary>Maximum file nodes retained and maximum expanded global-identification entries in a desktop revision store.</summary>
    public int MaxFileNodes { get; set; } = DefaultMaxFileNodes;

    /// <summary>Maximum transaction-log fragments followed while resolving committed file-node counts.</summary>
    public int MaxTransactionLogFragments { get; set; } = DefaultMaxTransactionLogFragments;

    /// <summary>Maximum transaction entries inspected while resolving committed file-node counts.</summary>
    public int MaxTransactionEntries { get; set; } = DefaultMaxTransactionEntries;

    /// <summary>Maximum object declarations retained while resolving a revision store.</summary>
    public int MaxObjects { get; set; } = DefaultMaxObjects;

    /// <summary>Maximum properties retained for one object.</summary>
    public int MaxPropertiesPerObject { get; set; } = DefaultMaxPropertiesPerObject;

    /// <summary>Maximum recursive nesting depth for child property sets.</summary>
    public int MaxPropertySetDepth { get; set; } = DefaultMaxPropertySetDepth;

    /// <summary>Maximum distinct current, conflict, and version-history object-space references traversed from one section.</summary>
    public int MaxPageGraphNodes { get; set; } = DefaultMaxPageGraphNodes;

    /// <summary>Maximum nesting depth across conflict and version-history page relationships.</summary>
    public int MaxPageRelationshipDepth { get; set; } = DefaultMaxPageRelationshipDepth;

    /// <summary>Maximum decoded coordinate and pressure values retained for one native ink path.</summary>
    public int MaxInkPathValues { get; set; } = DefaultMaxInkPathValues;

    /// <summary>Maximum bytes materialized for one image or embedded file.</summary>
    public long MaxAssetBytes { get; set; } = DefaultMaxAssetBytes;

    /// <summary>Maximum bytes materialized across all assets in one read operation.</summary>
    public long MaxTotalAssetBytes { get; set; } = DefaultMaxTotalAssetBytes;

    /// <summary>Maximum number of stream objects decoded from an alternative package-store file.</summary>
    public int MaxStreamObjects { get; set; } = DefaultMaxStreamObjects;

    /// <summary>Maximum nesting depth for compound stream objects in an alternative package-store file.</summary>
    public int MaxStreamObjectDepth { get; set; } = DefaultMaxStreamObjectDepth;

    /// <summary>
    /// When true, violations of required header values fail immediately. When false,
    /// recoverable mismatches are returned as diagnostics where safe continuation is possible.
    /// </summary>
    public bool StrictHeaderValidation { get; set; } = true;

    /// <summary>
    /// When true, transaction sentinel checksums are validated before their file-node counts are accepted.
    /// Set to false only for compatibility with a known producer that emits non-conforming checksums.
    /// </summary>
    public bool ValidateTransactionChecksums { get; set; } = true;

    /// <summary>
    /// When true, unsupported objects and properties retain their encoded bytes for later round-trip writing.
    /// </summary>
    public bool PreserveUnknownData { get; set; } = true;

    /// <summary>
    /// Folder holding attachments that OneNote stored outside the section (<c>{guid}.onebin</c> files).
    /// When <see langword="null"/>, a section read from a path uses the <c>&lt;name&gt;_onefiles</c> folder beside it,
    /// and a section read from a stream resolves no external attachments.
    /// </summary>
    public string? ExternalFileFolder { get; set; }

    /// <summary>
    /// Called with the full path of each external attachment file before it is opened. Return <see langword="false"/>
    /// to refuse the file: the attachment keeps its metadata, has no payload, and the section reports
    /// <c>ONENOTE_EXTERNAL_FILE_REFUSED</c>. Files whose final target, links included, is outside the onefiles folder
    /// are always refused; use this to apply further limits, such as allowed folders.
    /// </summary>
    public Func<string, bool>? ExternalFilePathFilter { get; set; }

    /// <summary>
    /// File name of a notebook loaded from a stream, such as <c>Team.onepkg</c>. It names the notebook and its diagnostics;
    /// null uses <c>notebook.onepkg</c> for a package and <c>Open Notebook.onetoc2</c> for a table of contents.
    /// </summary>
    public string? SourceName { get; set; }

    /// <summary>Loads each notebook section's pages and assets instead of returning table-of-contents metadata only.</summary>
    public bool LoadSectionContent { get; set; } = true;

    /// <summary>
    /// Continues loading other notebook sections when one section is corrupt, encrypted, or uses an
    /// unsupported legacy variant. The failed section remains in the hierarchy and a diagnostic is emitted.
    /// </summary>
    public bool ContinueOnSectionError { get; set; } = true;

    /// <summary>Recursively loads nested section-group table-of-contents files.</summary>
    public bool RecurseSectionGroups { get; set; } = true;

    /// <summary>Includes the special <c>OneNote_RecycleBin</c> section group.</summary>
    public bool IncludeRecycleBin { get; set; }

    /// <summary>Maximum nested section-group depth.</summary>
    public int MaxSectionGroupDepth { get; set; } = DefaultMaxSectionGroupDepth;

    /// <summary>Maximum total number of table-of-contents entries across the notebook.</summary>
    public int MaxNotebookEntries { get; set; } = 10000;

    /// <summary>Maximum number of files stored in a <c>.onepkg</c> cabinet.</summary>
    public int MaxPackageEntries { get; set; } = 10000;

    /// <summary>Maximum total bytes after expanding a <c>.onepkg</c> cabinet.</summary>
    public long MaxPackageExpandedBytes { get; set; } = 1024L * 1024L * 1024L;

    /// <summary>Maximum expanded size of one <c>.onepkg</c> entry.</summary>
    public long MaxPackageEntryBytes { get; set; } = DefaultMaxInputBytes;

    /// <summary>Resolves an external file-data name such as <c>{guid}.onebin</c>; set by package and round-trip readers.</summary>
    internal Func<string, OneNoteBinaryPayload?>? ExternalFileResolver { get; set; }

    /// <summary>Opens each notebook file read from a path. Set by hosts that limit which folders may be read; attachment files use <see cref="ExternalFilePathFilter"/>.</summary>
    internal Func<string, FileStream>? OpenFile { get; set; }

    internal FileStream OpenForRead(string path) => OpenFile?.Invoke(path)
        ?? new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);

    internal void Validate() {
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxInputBytes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxFileNodeListFragments, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxFileNodes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTransactionLogFragments, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTransactionEntries, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxObjects, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxPropertiesPerObject, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxPropertySetDepth, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxPageGraphNodes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxPageRelationshipDepth, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxInkPathValues, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxAssetBytes, 1);
        if (MaxTotalAssetBytes < MaxAssetBytes) {
            throw new ArgumentOutOfRangeException(nameof(MaxTotalAssetBytes), "MaxTotalAssetBytes must be at least MaxAssetBytes.");
        }
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxStreamObjects, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxStreamObjectDepth, 1);
    }
}
