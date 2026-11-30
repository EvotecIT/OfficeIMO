namespace OfficeIMO.Archives;

/// <summary>
/// Controls archive selection in Reader and bounded ZIP metadata traversal.
/// </summary>
public sealed class ArchiveTraversalOptions {
    /// <summary>Optional cumulative budget for input and physical entries. Preflight alone does not charge it.
    /// An already-opened ZipArchive charges only entries; an existing inspection retains its own original budget.</summary>
    public ArchiveOperationBudget? OperationBudget { get; set; }
    /// <summary>Explicit code page for unflagged non-ASCII ZIP names. Null retains strict ASCII/UTF-8 admission;
    /// the UTF-8 flag always takes precedence. No host-locale inference occurs. Applies to stream/path input;
    /// already-opened ZipArchive and ArchiveInspection instances retain their owner's decoding policy.</summary>
    public int? ZipLegacyCodePage { get; set; }
    /// <summary>Password for encrypted ZIP members (traditional ZipCrypto and WinZip AES), encoded as UTF-8. Null leaves
    /// encrypted members unreadable: they raise <see cref="ArchivePasswordException"/> when opened.</summary>
    public string? ZipPassword { get; set; }

    /// <summary>
    /// Maximum number of entries to emit.
    /// </summary>
    public int MaxEntries { get; set; } = 5000;

    /// <summary>
    /// Maximum number of physical archive entries, including rejected files and directories, before archive metadata is materialized.
    /// Defaults to 10,000. This is independent of <see cref="MaxEntries"/>.
    /// </summary>
    public int MaxPhysicalEntries { get; set; } = 10_000;

    /// <summary>Maximum compressed archive bytes inspected. Defaults to 512 MiB.</summary>
    public long MaxArchiveBytes { get; set; } = 512L * 1024 * 1024;

    /// <summary>Maximum warning records retained. The final record becomes an overflow summary when needed. Defaults to 256.</summary>
    public int MaxWarnings { get; set; } = 256;

    /// <summary>
    /// Maximum path depth for entries.
    /// </summary>
    public int MaxDepth { get; set; } = 16;

    /// <summary>
    /// Maximum total uncompressed bytes across emitted entries.
    /// </summary>
    public long? MaxTotalUncompressedBytes { get; set; } = 512L * 1024 * 1024;

    /// <summary>
    /// Optional maximum uncompressed size for a single file entry.
    /// </summary>
    public long? MaxEntryUncompressedBytes { get; set; } = 128L * 1024 * 1024;

    /// <summary>
    /// Optional maximum uncompressed/compressed ratio for a single ZIP file entry.
    /// Helps reject high-expansion entries from suspicious archives.
    /// </summary>
    public double? MaxCompressionRatio { get; set; } = 300;

    /// <summary>
    /// When true, includes directory entries.
    /// </summary>
    public bool IncludeDirectoryEntries { get; set; }

    /// <summary>
    /// When true, entry order is deterministic (ordinal by FullName).
    /// </summary>
    public bool DeterministicOrder { get; set; } = true;
}
