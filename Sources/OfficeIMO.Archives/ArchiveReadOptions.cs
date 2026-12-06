namespace OfficeIMO.Archives;

/// <summary>Finite limits for verified in-memory archive member reads.</summary>
public sealed class ArchiveReadOptions {
    internal const int DefaultMaxEntryBytes = 16 * 1024 * 1024;
    internal const long DefaultMaxWindowBytes = 64L * 1024 * 1024;
    /// <summary>Optional cumulative budget shared with related and nested archive operations.</summary>
    public ArchiveOperationBudget? OperationBudget { get; set; }
    /// <summary>Explicit code page for unflagged non-ASCII ZIP names. Null retains strict ASCII/UTF-8 admission;
    /// the UTF-8 flag always takes precedence. No host-locale inference occurs.</summary>
    public int? ZipLegacyCodePage { get; set; }
    /// <summary>Password for encrypted ZIP members (traditional ZipCrypto and WinZip AES), encoded as UTF-8. Null leaves
    /// encrypted members unreadable: they raise <see cref="ArchivePasswordException"/> when opened.</summary>
    public string? ZipPassword { get; set; }
    /// <summary>Password for 7z AES data or encoded headers. Null means no credential; an empty string is a supplied password.</summary>
    public string? SevenZipPassword { get; set; }
    /// <summary>Maximum 7z signature start offset to scan after prepended bytes. Zero reads from offset zero only.</summary>
    public int MaxSevenZipPrefixBytes { get; set; }
    /// <summary>Maximum passive prefix length before the first ZIP record. Zero keeps standard ZIP admission.</summary>
    public int MaxZipPrefixBytes { get; set; }

    /// <summary>Maximum compressed input bytes, including unselected members. Defaults to 64 MiB. Nonseekable input is snapshotted first, within this limit; depending on the reader the snapshot stays in memory, bounded by Int32.MaxValue, or moves to a temporary file beyond 8 MiB.</summary>
    public long MaxInputBytes { get; set; } = 64L * 1024 * 1024;
    /// <summary>Maximum archive members, including directories and unselected files.
    /// A split member in RAR5 or legacy RAR counts once across all its volume parts.
    /// Compressed input and volume count have separate limits.</summary>
    public int MaxEntryCount { get; set; } = 10000;
    /// <summary>Maximum declared size of any member, selected or not. Defaults to 16 MiB. Selected in-memory members are also bounded by Int32.MaxValue.</summary>
    public long MaxEntryBytes { get; set; } = DefaultMaxEntryBytes;
    /// <summary>Maximum expanded data, including a selected solid folder's siblings and required RAR5 predecessors.
    /// Defaults to 64 MiB.</summary>
    public long MaxExpandedBytes { get; set; } = 64L * 1024 * 1024;
    /// <summary>Maximum decompression work for 7z, RAR5, Zstandard, xz, lzip, LZ4 and bzip2. RAR5 charges packed and decoded bytes,
    /// retained history, verification, table setup and filter processing. Zstandard charges each block before decoding it: its input
    /// plus its largest possible output (the block maximum for a compressed block), at least 4 KiB per block. It also
    /// charges at least 4 KiB per skippable frame or its full size when larger, the dictionary copied into every frame that uses one, and the history copied
    /// when it grows or when a long window slides. xz and lzip charge every decoded byte, 68 KiB before each block or
    /// member decoder is created and each reset of the LZMA models. xz also charges 4 KiB per stream, scanned stream padding
    /// and one pass over the decoded bytes for each Delta or branch filter.
    /// ZIP LZMA and LZMA-alone charge packed and decoded work, decoder setup, model initialization and history copying.
    /// LZ4 charges packed bytes, block and frame overhead,
    /// decoded bytes, checksum passes and retained history copies. Defaults to 2 GiB.</summary>
    public long MaxDecompressionWorkBytes { get; set; } = 2L * 1024 * 1024 * 1024;
    /// <summary>Maximum decoder history or block capacity, checked before any history is
    /// allocated. Defaults to 64 MiB. For Zstandard that covers zstd's default parameters at levels up to 19; levels 20 to
    /// 22 with <c>--ultra</c>, and <c>--long</c> or an explicit <c>windowLog</c>, can declare 128 MiB or more and need a
    /// higher limit. It applies to the window descriptor, to the declared content size of a single-segment frame, which is
    /// that frame's window, and to the content of a supplied dictionary. Each frame starts with a buffer for its dictionary
    /// and two blocks. For xz and lzip it applies to each block's LZMA2 dictionary and each member's LZMA dictionary; the
    /// presets up to <c>xz -9</c> (64 MiB) and <c>lzip -9</c> (32 MiB) fit the default. ZIP LZMA and LZMA-alone
    /// apply a 4 KiB minimum and a 512 MiB managed maximum to the declared dictionary. History grows towards the
    /// window only as output is produced. LZ4 requires an allowance of at least its fixed 64 KiB window.
    /// bzip2 checks the level's declared block capacity of 100,000 to 900,000 bytes.
    /// For BCJ2 inputs, LZMA dictionaries are raised to at least 4 KiB. LZMA and LZMA2 then cap history at the decoded input size.
    /// Unix compress bounds its dictionary and phrase workspace at eight bytes per code slot.
    /// RAR5 supports declared dictionaries up to 64 MiB. It bounds retained history by the group starter's dictionary
    /// and the unpacked size of the required prefix. Legacy RAR version 29 retains at most 64 KiB of history under this limit.</summary>
    public long MaxWindowBytes { get; set; } = DefaultMaxWindowBytes;
    /// <summary>Maximum member path segments.</summary>
    public int MaxPathDepth { get; set; } = 64;
    /// <summary>Maximum characters in an authored relative member path.</summary>
    public int MaxPathLength { get; set; } = 1024;
    /// <summary>Optional selector receiving each normalized relative file path once.
    /// All members still undergo metadata, path and collision validation.</summary>
    public Func<string, bool>? IncludeFile { get; set; }
    /// <summary>Password for qualified RAR5 AES-256 archives and ordered volume sets. Null means no password was supplied.</summary>
    public string? Rar5Password { get; set; }

    internal ArchiveLimits Limits() => new(new ArchiveExtractionOptions {
        OperationBudget = OperationBudget, ZipLegacyCodePage = ZipLegacyCodePage, ZipPassword = ZipPassword, SevenZipPassword = SevenZipPassword,
        MaxSevenZipPrefixBytes = MaxSevenZipPrefixBytes, MaxZipPrefixBytes = MaxZipPrefixBytes, MaxWindowBytes = MaxWindowBytes,
        MaxInputBytes = MaxInputBytes, MaxEntryCount = MaxEntryCount, MaxEntryBytes = MaxEntryBytes,
        MaxExpandedBytes = MaxExpandedBytes, MaxDecompressionWorkBytes = MaxDecompressionWorkBytes, MaxPathDepth = MaxPathDepth, MaxPathLength = MaxPathLength,
        IncludeFile = IncludeFile,
        Rar5Password = Rar5Password
    });
}
