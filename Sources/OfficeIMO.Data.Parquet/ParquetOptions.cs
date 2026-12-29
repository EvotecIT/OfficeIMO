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
[PowerForge.Fluent.Fluent]
public sealed class ParquetReaderOptions {
    /// <summary>Gets or sets the top-level column names to read, in output order. Null selects all columns.</summary>
    public IReadOnlyList<string>? Columns { get; set; }
    /// <summary>Gets or sets the zero-based row groups to read, in output order. Null selects all groups.</summary>
    public IReadOnlyList<int>? RowGroups { get; set; }
    /// <summary>
    /// Gets or sets the longest file, in bytes, that the reader opens. The reader seeks to the footer and the selected column
    /// chunks, so it reads only part of a large file; the default, 64 GiB, bounds the offsets a footer may point to.
    /// </summary>
    public long MaxInputBytes { get; set; } = 64L * 1024 * 1024 * 1024;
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
    /// <summary>
    /// Returns top-level decimals declared with more than 28 digits as <see cref="decimal"/> instead of <see cref="ParquetDecimal"/>,
    /// for bulk copy and other consumers that only know .NET types. Applies to <see cref="ParquetReader"/>; a value that doesn't
    /// fit throws <see cref="OverflowException"/> when it is read.
    /// </summary>
    public bool WideDecimalAsDecimal { get; set; }
    /// <summary>Keeps the source stream open when the reader is disposed. Applies to the stream overloads of
    /// <see cref="ParquetFile.Open(Stream, ParquetReaderOptions?, CancellationToken)"/> and
    /// <see cref="ParquetFile.OpenColumns(Stream, ParquetReaderOptions?, CancellationToken)"/>. Defaults to true; set it to false to hand the stream to the reader.</summary>
    public bool LeaveOpen { get; set; } = true;
}

/// <summary>Controls row grouping, encoding and output limits.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>, as on every save. Parquet stores
/// each value at the precision its column declares: a <see cref="DateTime"/> or <see cref="TimeSpan"/> is truncated to the column's
/// unit (microseconds for a default timestamp column), and the loss policy does not block that. <see cref="OfficeOutputOptions.FileConflict"/> applies to path writes and
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the bytes written. Parquet values are not culture-formatted and the
/// writer reports no progress, so <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must
/// stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class ParquetWriterOptions : OfficeOutputOptions {
    /// <summary>Creates write options with the defaults.</summary>
    public ParquetWriterOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>
    /// Gets or sets the maximum rows in each row group. A row group also closes when its buffered values reach
    /// <see cref="RowGroupBytes"/>, whichever comes first. The default matches the reader's <see cref="ParquetReaderOptions.MaxRowsPerGroup"/>.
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
    public bool DictionaryEncoding { get; set; } = true;
    /// <summary>
    /// Indicates whether <see cref="ParquetType.Int32"/> and <see cref="ParquetType.Int64"/> columns use DELTA_BINARY_PACKED
    /// when dictionary encoding doesn't apply and delta encoding is smaller than PLAIN. Dates, times, timestamps and decimals
    /// stay PLAIN because some readers don't accept them delta-encoded. Turn off, together with <see cref="DictionaryEncoding"/>,
    /// for readers that only accept PLAIN values.
    /// </summary>
    public bool DeltaEncoding { get; set; } = true;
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

    /// <summary>Creates an independent copy.</summary>
    public ParquetWriterOptions Clone() => (ParquetWriterOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ParquetWriterOptions {
            RowsPerGroup = RowsPerGroup, RowGroupBytes = RowGroupBytes, Compression = Compression,
            DictionaryEncoding = DictionaryEncoding, DeltaEncoding = DeltaEncoding,
            MaxPageBytes = MaxPageBytes, MaxBufferedBytes = MaxBufferedBytes, MaxRowGroups = MaxRowGroups,
            MaxFooterBytes = MaxFooterBytes, MaxMetadataItems = MaxMetadataItems
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (RowsPerGroup <= 0 || RowGroupBytes <= 0 || MaxPageBytes <= 0 || MaxBufferedBytes <= 0
            || MaxRowGroups <= 0 || MaxFooterBytes <= 0 || MaxMetadataItems <= 0 || !Enum.IsDefined(typeof(ParquetCompression), Compression))
            throw new ArgumentOutOfRangeException(nameof(ParquetWriterOptions), "Parquet write limits must be positive and the codec defined.");
        RejectCulture("Parquet");
        if (Progress != null) throw new ArgumentException("Parquet writing reports no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy one write works on.</summary>
    internal static ParquetWriterOptions Snapshot(ParquetWriterOptions? options) {
        ParquetWriterOptions copy = options?.Clone() ?? new ParquetWriterOptions();
        copy.Validate();
        return copy;
    }
}
