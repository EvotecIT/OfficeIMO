using OfficeIMO.Archives;

namespace OfficeIMO.Reader.Archives;

/// <summary>
/// Controls archive input, which members are read, nested archives and optional container kinds for archive ingestion.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderArchiveOptions {
    /// <summary>Which archive members are read: counts, sizes, depth, compression ratio and order.</summary>
    public ArchiveTraversalOptions? Traversal { get; set; }

    /// <summary>Optional cumulative budget shared with related and nested archive operations.</summary>
    public ArchiveOperationBudget? OperationBudget { get; set; }

    /// <summary>Password for encrypted ZIP, 7z, RAR5 and legacy RAR members.</summary>
    public string? Password { get; set; }

    /// <summary>Code page for ZIP names without the UTF-8 flag and legacy RAR names that are not valid UTF-8, such as 437.
    /// Without one, a ZIP member with such a name is read under its code page 437 name with a warning, and a legacy RAR archive is
    /// refused.</summary>
    public int? ZipLegacyCodePage { get; set; }

    /// <summary>Code page for TAR names that are not valid UTF-8. Without one, such an archive is refused.</summary>
    public int? TarLegacyCodePage { get; set; }

    /// <summary>Maximum archive size in bytes. Defaults to 512 MiB.</summary>
    public long MaxInputBytes { get; set; } = 512L * 1024 * 1024;

    /// <summary>Maximum members inventoried in one archive, before selection. Defaults to 200,000.</summary>
    public int MaxEntryCount { get; set; } = 200_000;

    /// <summary>
    /// When true, archive members that are themselves archives (ZIP, 7z, CAB, TAR plain or compressed, single compressed
    /// files, and MSI when <see cref="ReadInstallerPackages"/> is set) are read recursively.
    /// </summary>
    public bool ReadNestedArchives { get; set; } = true;

    /// <summary>
    /// Maximum recursion depth for nested archives. 0 means top-level only.
    /// </summary>
    public int MaxNestedDepth { get; set; } = 2;

    /// <summary>
    /// Optional max byte size for materializing a nested archive.
    /// </summary>
    public long? MaxNestedArchiveBytes { get; set; } = 64L * 1024 * 1024;

    /// <summary>
    /// When true, Windows Installer packages (.msi) are read through their embedded cabinets, at the top level and
    /// when nested. Off by default: installers are large and rarely hold documents, so other packages are reported
    /// with a warning instead.
    /// </summary>
    public bool ReadInstallerPackages { get; set; }
}
