namespace OfficeIMO.Archives;

/// <summary>Finite limits and settings for reading an archive: opening it, reading members from it and, through
/// <see cref="ArchiveExtractionOptions"/>, extracting it.</summary>
[PowerForge.Fluent.Fluent]
public class ArchiveReaderOptions {
    /// <summary>The archive's file name, used when a stream carries no name of its own. A .br or .tar.br name selects Brotli,
    /// a .lzma name selects LZMA-alone, and a single compressed file is extracted under this name without its compression
    /// suffix when the stream stores no name. Paths set it from the file name automatically.</summary>
    public string? SourceName { get; set; }
    /// <summary>Receives progress after each file that extraction stages, with the running count and byte total.</summary>
    public IProgress<ArchiveProgress>? Progress { get; set; }
    /// <summary>Optional cumulative budget shared with related and nested archive operations.</summary>
    public ArchiveOperationBudget? OperationBudget { get; set; }
    /// <summary>Explicit code page for unflagged non-ASCII ZIP and legacy RAR names. Null retains strict ASCII/UTF-8 admission;
    /// the UTF-8 flag always takes precedence. No host-locale inference occurs.</summary>
    public int? ZipLegacyCodePage { get; set; }
    /// <summary>Code page for TAR member names and link targets that are not valid UTF-8, such as 28591 (Latin-1). Null, the
    /// default, refuses such names, because TAR does not record their encoding. Valid UTF-8 names are never affected.</summary>
    public int? TarLegacyCodePage { get; set; }
    /// <summary>Password for encrypted members and headers: ZIP ZipCrypto and WinZip AES, 7z AES, RAR5 AES-256 and legacy RAR AES-128. ZIP and RAR5 encode it as UTF-8, 7z and legacy RAR as UTF-16.
    /// Null means no password was supplied and encrypted members raise <see cref="OfficePasswordException"/> when read;
    /// an empty string is a supplied password.</summary>
    public string? Password { get; set; }
    /// <summary>Apply ZIP expansion limits to selected reads. By default the inventory also checks all declared
    /// member sizes against <see cref="MaxEntryBytes"/> and their sum against <see cref="MaxExpandedBytes"/>.
    /// Input size and entry count limits apply at inventory time in either mode.</summary>
    public bool DeferZipExpansionLimitsUntilRead { get; set; }
    /// <summary>Apply <see cref="MaxEntryBytes"/> to selected 7z members instead of all inventory entries.
    /// The complete containing folder still counts towards expansion and decompression work limits.</summary>
    public bool DeferSevenZipEntrySizeLimitUntilRead { get; set; }
    /// <summary>Apply <see cref="MaxEntryBytes"/> to selected TAR members instead of all inventory entries.
    /// The aggregate declared size and compressed-wrapper expansion still count towards their limits.</summary>
    public bool DeferTarEntrySizeLimitUntilRead { get; set; }
    /// <summary>Apply <see cref="MaxEntryBytes"/> to selected RAR5 members instead of all inventory entries.
    /// The aggregate declared size and the work and expansion of required solid predecessors still count towards their limits.</summary>
    public bool DeferRar5EntrySizeLimitUntilRead { get; set; }
    internal bool DeferRarLegacyEntrySizeLimitUntilRead { get; set; }
    /// <summary>Open a Debian binary package (.deb) as <see cref="ArchiveFormat.Deb"/>, listing the files it installs and checking
    /// them against the package's MD5 digests. By default a .deb opens as the ar archive it is, with its debian-binary, control
    /// and data members. Other ar archives are not affected.</summary>
    public bool OpenDebAsPackage { get; set; }
    /// <summary>Open a flat macOS installer package (.pkg) as <see cref="ArchiveFormat.Pkg"/>, listing the files its payloads
    /// install. The files of a product package are below the folder of the component they belong to. By default a .pkg opens as
    /// the XAR archive it is, with its PackageInfo or Distribution, Bom, Scripts and Payload members. Other XAR archives are not
    /// affected.</summary>
    public bool OpenPkgAsPackage { get; set; }
    /// <summary>Maximum 7z signature start offset to scan after prepended bytes. Zero reads from offset zero only.</summary>
    public int MaxSevenZipPrefixBytes { get; set; }
    /// <summary>Maximum passive prefix length before the first ZIP record. Zero keeps standard ZIP admission.</summary>
    public int MaxZipPrefixBytes { get; set; }

    /// <summary>Maximum decoder history, block capacity or dictionary workspace. Defaults to 64 MiB.
    /// Unix compress bounds its dictionary and phrase workspace at eight bytes per code slot.
    /// RAR5 checks the dictionary declarations of the selected member and its required predecessors before decoding.
    /// RAR5 also enforces MaxRar5DictionaryBytes. For BCJ2 inputs, LZMA dictionaries are raised to at least
    /// 4 KiB. LZMA and LZMA2 then cap history at the decoded input size. Listing and planning read metadata only.</summary>
    public long MaxWindowBytes { get; set; } = ArchiveDecompressionOptions.DefaultMaxWindowBytes;

    /// <summary>Maximum declared RAR5 dictionary in bytes. Defaults to 64 MiB and remains unchanged by
    /// <see cref="UseTrustedInputLimits"/>. Larger declarations appear as unsupported in inventory.
    /// Decoding also requires <see cref="MaxWindowBytes"/> to cover the declaration. Algorithm version 0
    /// supports up to 1 GiB. History grows with decoded data.</summary>
    public long MaxRar5DictionaryBytes { get; set; } = ArchiveDecompressionOptions.DefaultMaxWindowBytes;
    /// <summary>Maximum ratio of decoded bytes to input bytes for the whole operation, checked as content is decoded.
    /// Null, the default, disables the check; the expanded-size limits still apply.</summary>
    public double? MaxCompressionRatio { get; set; }
    /// <summary>Maximum input snapshot size. Defaults to 512 MiB. Snapshots above 64 MiB go to a private temporary file,
    /// except CAB and MSI, which are held as arrays and so also require an Int32 length.</summary>
    public long MaxInputBytes { get; set; } = 512L * 1024 * 1024;
    /// <summary>Maximum ZIP/CAB file records or MSI File rows, including unsupported and empty members.</summary>
    public int MaxEntryCount { get; set; } = 200000;
    /// <summary>Maximum distinct embedded cabinets, including cabinets without mapped files.</summary>
    public int MaxCabinetCount { get; set; } = 256;
    /// <summary>Maximum declared size of a file member or bytes returned by one storage-stream read. Members of ar, ISO 9660,
    /// UDF, cpio without checksums and uncompressed TAR other than sparse members are read in place from the snapshot, so their size is bounded only by
    /// this limit, not by memory or <see cref="MaxTemporaryBytes"/>.</summary>
    public long MaxEntryBytes { get; set; } = 256L * 1024 * 1024;
    /// <summary>Maximum private decoded data on disk during one operation. CopyTo and ReadMembersToTemporaryStorage
    /// check the peak combined size of the output file and the active folder's BCJ2 intermediate files before staging.
    /// OpenRead stages a decoded member above 8 MiB in a temporary file when it fits within this limit, and in memory otherwise;
    /// stored members it can read in place need neither.
    /// Defaults to 256 MiB. Input snapshots and filesystem extraction destinations have separate limits.</summary>
    public long MaxTemporaryBytes { get; set; } = DefaultMaxTemporaryBytes;

    internal const long DefaultMaxTemporaryBytes = 256L * 1024 * 1024;
    /// <summary>Maximum declared aggregate CAB folder/file expansion at inventory time, and cumulative
    /// decoded folder, RAR5 predecessor or raw storage-stream bytes across subsequent reads. A grouped read charges
    /// each selected folder or required RAR5 prefix once. Separate calls charge for their own decoding.</summary>
    public long MaxExpandedBytes { get; set; } = 1024L * 1024 * 1024;
    /// <summary>Maximum cumulative decompression and verification work. Defaults to 2 GiB and uses the same decoder charges as extraction.</summary>
    public long MaxDecompressionWorkBytes { get; set; } = 2L * 1024 * 1024 * 1024;
    /// <summary>Maximum metadata bytes. Applies to MSI metadata, 7z and RAR5 indexes, RPM headers, Debian control archives, XAR tables of contents, ISO 9660 descriptors, path tables, directories and SUSP data, WIM lookup tables and directory trees, and the directory and local
    /// records examined across candidates when scanning explicit ZIP volumes or opt-in ZIP prefixes.</summary>
    public long MaxMetadataBytes { get; set; } = 64L * 1024 * 1024;
    /// <summary>Maximum rows per MSI metadata table.</summary>
    public int MaxTableRows { get; set; } = 200000;
    /// <summary>Maximum entries in the MSI string pool, excluding the null reference.</summary>
    public int MaxStringPoolEntries { get; set; } = 200000;
    /// <summary>Maximum CAB folder, file and CFDATA records visited while building the inventory, summed across all cabinets.
    /// Also bounds the MSI compound directory slots. Defaults to 1,000,000.</summary>
    public int MaxDirectoryRecords { get; set; } = DefaultMaxDirectoryRecords;

    internal const int DefaultMaxDirectoryRecords = 1000000;
    /// <summary>Maximum structural path depth for MSI, ISO 9660 and WIM.</summary>
    public int MaxPathDepth { get; set; } = 64;
    /// <summary>Maximum characters in an assembled MSI, ISO 9660 or WIM member path.</summary>
    public int MaxPathLength { get; set; } = 1024;

    /// <summary>The largest decoder window an array can hold, used by <see cref="UseTrustedInputLimits"/>.</summary>
    internal const long LargestArrayWindowBytes = 0x7FFFFFC7;

    /// <summary>Lifts the size, count and work limits for input from a source you trust, such as your own backups or build
    /// output: input, entry, expanded, temporary, metadata and decompression-work sizes, entry, cabinet, table, string-pool
    /// and directory-record counts, and the decoder window up to the largest array. Path depth and length limits,
    /// <see cref="MaxCompressionRatio"/>, the operation budget, checksums, path safety and link handling still apply.
    /// Untrusted input keeps the defaults.</summary>
    public void UseTrustedInputLimits() {
        MaxInputBytes = long.MaxValue;
        MaxEntryCount = int.MaxValue;
        MaxCabinetCount = int.MaxValue;
        MaxEntryBytes = long.MaxValue;
        MaxTemporaryBytes = long.MaxValue;
        MaxExpandedBytes = long.MaxValue;
        MaxDecompressionWorkBytes = long.MaxValue;
        MaxMetadataBytes = long.MaxValue;
        MaxTableRows = int.MaxValue;
        MaxStringPoolEntries = int.MaxValue;
        MaxDirectoryRecords = int.MaxValue;
        MaxWindowBytes = LargestArrayWindowBytes;
    }
}
