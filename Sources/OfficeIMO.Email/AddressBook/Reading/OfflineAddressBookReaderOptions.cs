namespace OfficeIMO.Email.AddressBook;

/// <summary>Safety and compatibility limits for read-only OAB sessions.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfflineAddressBookReaderOptions {
    internal static OfflineAddressBookReaderOptions Defaults { get; } = new OfflineAddressBookReaderOptions();

    /// <summary>Logical file name of a stream source, used in diagnostics. Ignored when opening a path.</summary>
    public string? SourceName { get; set; }

    /// <summary>Maximum bytes in one OAB component.</summary>
    public long MaxInputBytes { get; set; } = 64L * 1024 * 1024 * 1024;
    /// <summary>Maximum .oab files discovered below a directory root.</summary>
    public int MaxDiscoveredFiles { get; set; } = 4096;
    /// <summary>Maximum directory recursion depth.</summary>
    public int MaxDirectoryDepth { get; set; } = 16;
    /// <summary>Maximum bytes in the version 4 schema metadata structure.</summary>
    public int MaxMetadataBytes { get; set; } = 8 * 1024 * 1024;
    /// <summary>Maximum definitions in either header or entry property table.</summary>
    public int MaxPropertiesPerTable { get; set; } = 4096;
    /// <summary>Maximum bytes in one header or address-book-object record.</summary>
    public int MaxRecordBytes { get; set; } = 16 * 1024 * 1024;
    /// <summary>Maximum encoded bytes in one string value.</summary>
    public int MaxStringBytes { get; set; } = 4 * 1024 * 1024;
    /// <summary>Maximum bytes in one binary value.</summary>
    public int MaxBinaryBytes { get; set; } = 16 * 1024 * 1024;
    /// <summary>Maximum values in one multi-valued property.</summary>
    public int MaxValuesPerProperty { get; set; } = 100_000;
    /// <summary>Maximum declared records in one Full Details file.</summary>
    public long MaxDeclaredEntries { get; set; } = 100_000_000;
    /// <summary>Code page used for OAB PtypString8 values.</summary>
    public int String8CodePage { get; set; } = 1252;
    /// <summary>Whether decoded MAPI properties retain their original OAB value encoding.</summary>
    public bool RetainRawPropertyBytes { get; set; } = true;
    /// <summary>Maximum total filesystem entries inspected during directory discovery, including non-OAB entries.</summary>
    public int MaxDirectoryEntries { get; set; } = 100_000;

    internal OfflineAddressBookReaderOptions Validated() {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxInputBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDiscoveredFiles);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxDirectoryDepth);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxMetadataBytes, 16);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxPropertiesPerTable);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxRecordBytes, 5);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxStringBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxBinaryBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxValuesPerProperty);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDeclaredEntries);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(String8CodePage);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDirectoryEntries);
        return this;
    }

}
