namespace OfficeIMO.Archives;

/// <summary>Finite resource and selection limits for one archive extraction.</summary>
public sealed class ArchiveExtractionOptions {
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
    /// <summary>Password for qualified RAR5 AES-256 archives and ordered volume sets. Null means no password was supplied.</summary>
    public string? Rar5Password { get; set; }
    /// <summary>Maximum 7z signature start offset to scan after prepended bytes. Zero reads from offset zero only.</summary>
    public int MaxSevenZipPrefixBytes { get; set; }
    /// <summary>Maximum passive prefix length before the first ZIP record. Zero keeps standard ZIP admission.</summary>
    public int MaxZipPrefixBytes { get; set; }

    /// <summary>Allowed package formats. Null permits every supported format.
    /// A compression wrapper is refused before decoding when neither its single-file nor its TAR format is allowed.
    /// Otherwise the decoded format is checked before publication. A .lzma path or source name selects LZMA-alone.</summary>
    public IReadOnlyCollection<ArchiveFormat>? AllowedFormats { get; set; }
    /// <summary>Maximum history window, dictionary workspace or block capacity. Unix compress bounds its dictionary
    /// and phrase workspace at eight bytes per code slot. Defaults to 64 MiB, which
    /// covers zstd levels up to 19, <c>xz -9</c> and <c>lzip -9</c>. zstd levels 20 to 22 with <c>--ultra</c>, and
    /// <c>--long</c> or an explicit <c>windowLog</c>, can declare 128 MiB or more and need a higher limit. RAR5 supports
    /// declared dictionaries up to 64 MiB. It bounds retained history by the group starter's dictionary and the unpacked
    /// size of the required prefix. For BCJ2 inputs, LZMA dictionaries are raised to at least 4 KiB.
    /// LZMA and LZMA2 then cap history at the decoded input size.</summary>
    public long MaxWindowBytes { get; set; } = ArchiveReadOptions.DefaultMaxWindowBytes;
    /// <summary>Restores the three archived Unix execute bits on regular files on supported .NET Unix hosts.
    /// Other mode bits retain the filesystem defaults.</summary>
    public bool RestoreUnixExecutePermissions { get; set; }
    /// <summary>Maximum package size in bytes. Defaults to 512 MiB.</summary>
    public long MaxInputBytes { get; set; } = 512L * 1024 * 1024;
    /// <summary>Maximum number of declared archive members or MSI File rows.</summary>
    public int MaxEntryCount { get; set; } = 200000;
    /// <summary>Maximum volumes in an explicitly supplied cabinet set or distinct embedded MSI cabinets.
    /// Defaults to 256, including cabinets with empty or unselected files.</summary>
    public int MaxCabinetCount { get; set; } = 256;
    /// <summary>Maximum expanded size of any member. Defaults to 256 MiB.</summary>
    public long MaxEntryBytes { get; set; } = 256L * 1024 * 1024;
    /// <summary>Maximum aggregate expanded bytes. CAB folder decoding also observes this bound.</summary>
    public long MaxExpandedBytes { get; set; } = 1024L * 1024 * 1024;
    /// <summary>Maximum aggregate decompression and verification work for the selected archive or its embedded containers.
    /// Defaults to 2 GiB, independently of expanded content. Each frame charges the greatest of 32 KiB,
    /// its complete CFDATA record size, and its expanded size plus any MSZIP dictionary replay.
    /// This bounds processing work rather than measuring exact CPU time.</summary>
    public long MaxDecompressionWorkBytes { get; set; } = 2L * 1024 * 1024 * 1024;
    /// <summary>Maximum metadata bytes. Defaults to 64 MiB. Applies to MSI metadata streams, 7z and RAR5 indexes,
    /// and the directory and local records examined across candidates when scanning explicit ZIP volumes or opt-in ZIP prefixes.</summary>
    public long MaxMetadataBytes { get; set; } = 64L * 1024 * 1024;
    /// <summary>Maximum rows per MSI metadata table.</summary>
    public int MaxTableRows { get; set; } = 200000;
    /// <summary>Maximum MSI string-pool entries, excluding the null reference. Defaults to 200,000, independently of table rows.</summary>
    public int MaxStringPoolEntries { get; set; } = 200000;
    /// <summary>Maximum output-path segments and structural MSI directory depth, including the root and '.' directories.</summary>
    public int MaxPathDepth { get; set; } = 64;
    /// <summary>Maximum characters in an authored relative output path.</summary>
    public int MaxPathLength { get; set; } = 1024;
    /// <summary>Optional file selection predicate receiving a normalized authored relative path.
    /// MSI aliases invoke it once with their deterministic logical target.
    /// All member names remain subject to safety, collision and payload-consistency checks.</summary>
    public Func<string, bool>? IncludeFile { get; set; }

    /// <summary>Copies these options with a replacement file selector. Any shared operation budget remains shared.</summary>
    public ArchiveExtractionOptions WithFileSelection(Func<string, bool>? includeFile) {
        var options = (ArchiveExtractionOptions)MemberwiseClone();
        options.IncludeFile = includeFile;
        return options;
    }
}
