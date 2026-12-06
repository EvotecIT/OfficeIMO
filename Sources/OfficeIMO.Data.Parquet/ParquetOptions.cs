namespace OfficeIMO.Data.Parquet;

/// <summary>Compression codecs that the Parquet writer can emit.</summary>
public enum ParquetCompression {
    /// <summary>Store page values without compression.</summary>
    Uncompressed = 0,
    /// <summary>Compress pages using raw Snappy blocks.</summary>
    Snappy = 1,
    /// <summary>Compress pages using GZIP.</summary>
    Gzip = 2,
    /// <summary>Compress pages using Zstandard.</summary>
    Zstandard = 6
}

/// <summary>Controls projection, row-group selection and read limits.</summary>
public sealed class ParquetReadOptions {
    /// <summary>Gets or sets the top-level column names to read, in output order. Null selects all columns.</summary>
    public IReadOnlyList<string>? Columns { get; set; }
    /// <summary>Gets or sets the zero-based row groups to read, in output order. Null selects all groups.</summary>
    public IReadOnlyList<int>? RowGroups { get; set; }
    /// <summary>Gets or sets the maximum number of row groups in the file.</summary>
    public int MaxRowGroups { get; set; } = 16384;
    /// <summary>Gets or sets the maximum footer length in bytes.</summary>
    public int MaxFooterBytes { get; set; } = 16 * 1024 * 1024;
    /// <summary>Gets or sets the maximum number of fields and collection elements in the footer.</summary>
    public int MaxMetadataItems { get; set; } = 1_000_000;
    /// <summary>Gets or sets the maximum compressed or uncompressed page length in bytes.</summary>
    public int MaxPageBytes { get; set; } = 32 * 1024 * 1024;
    /// <summary>Gets or sets the maximum number of rows in a row group.</summary>
    public int MaxRowsPerGroup { get; set; } = 1_000_000;
    /// <summary>Gets or sets the cumulative limit for decoded pages and expanded values that the reader visits.</summary>
    public long MaxDecompressedBytes { get; set; } = 8L * 1024 * 1024 * 1024;
    /// <summary>
    /// Gets or sets a safety limit on decoded page data, levels and values retained per row group, which stops a
    /// malformed or hostile file from exhausting memory. The default, 1 GiB, fits row groups of 64 to 128 MB
    /// uncompressed, which decode to several times their stored size; raise it for larger row groups you trust.
    /// </summary>
    public long MaxBufferedBytes { get; set; } = 1024L * 1024 * 1024;
    /// <summary>Returns dates and times as their stored integer counts, preserving values outside the .NET temporal range.</summary>
    public bool TemporalAsInteger { get; set; }
    /// <summary>Indicates whether disposal leaves the source stream open.</summary>
    public bool LeaveOpen { get; set; }
}

/// <summary>Controls row grouping, encoding and output limits.</summary>
public sealed class ParquetWriteOptions {
    /// <summary>
    /// Gets or sets the maximum rows in each row group. A row group also closes when its buffered values reach
    /// <see cref="RowGroupBytes"/>, whichever comes first. The default matches the reader's <see cref="ParquetReadOptions.MaxRowsPerGroup"/>.
    /// </summary>
    public int RowsPerGroup { get; set; } = 1_000_000;
    /// <summary>
    /// Gets or sets the uncompressed size, in bytes, at which the row writer closes a row group. Large row groups keep
    /// per-group overhead low for column and projected reads. The default is 64 MiB.
    /// </summary>
    public long RowGroupBytes { get; set; } = 64L * 1024 * 1024;
    /// <summary>Gets or sets the compression codec.</summary>
    public ParquetCompression Compression { get; set; } = ParquetCompression.Snappy;
    /// <summary>Indicates whether to use dictionary encoding when it reduces the encoded size.</summary>
    public bool UseDictionary { get; set; } = true;
    /// <summary>
    /// Indicates whether <see cref="ParquetType.Int32"/> and <see cref="ParquetType.Int64"/> columns use DELTA_BINARY_PACKED
    /// when dictionary encoding doesn't apply and delta encoding is smaller than PLAIN. Dates, times, timestamps and decimals
    /// stay PLAIN because some readers don't accept them delta-encoded. Turn off, together with <see cref="UseDictionary"/>,
    /// for readers that only accept PLAIN values.
    /// </summary>
    public bool UseDeltaEncoding { get; set; } = true;
    /// <summary>Gets or sets the maximum uncompressed page size in bytes.</summary>
    public int MaxPageBytes { get; set; } = 16 * 1024 * 1024;
    /// <summary>
    /// Gets or sets the most memory, in bytes, that values buffered for one row group may take. A row group closes
    /// before reaching it; a single row that does not fit is rejected.
    /// </summary>
    public long MaxBufferedBytes { get; set; } = 256L * 1024 * 1024;
    /// <summary>Gets or sets the maximum footer length in bytes.</summary>
    public int MaxFooterBytes { get; set; } = 16 * 1024 * 1024;
    /// <summary>Gets or sets the maximum number of fields and collection elements in the footer.</summary>
    public int MaxMetadataItems { get; set; } = 1_000_000;
    /// <summary>Gets or sets the maximum row group count.</summary>
    public int MaxRowGroups { get; set; } = 16384;
}
