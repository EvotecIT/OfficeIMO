namespace OfficeIMO.Email.Store;

/// <summary>Bounds applied while reading a Thunderbird summary (<c>.msf</c>) file.</summary>
public sealed class ThunderbirdSummaryReaderOptions {
    /// <summary>Default bounds.</summary>
    public static ThunderbirdSummaryReaderOptions Default { get; } = new ThunderbirdSummaryReaderOptions();

    /// <summary>Creates summary reader bounds.</summary>
    public ThunderbirdSummaryReaderOptions(long maxInputBytes = 512L * 1024 * 1024, int maxAtoms = 4_000_000,
        int maxRows = 2_000_000, int maxTables = 10_000, int maxCellsPerRow = 512,
        int maxValueBytes = 1024 * 1024, int maxDiagnostics = 1_000) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxInputBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxAtoms);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxRows);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxTables);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxCellsPerRow);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxValueBytes);
        ArgumentOutOfRangeException.ThrowIfNegative(maxDiagnostics);
        MaxInputBytes = maxInputBytes;
        MaxAtoms = maxAtoms;
        MaxRows = maxRows;
        MaxTables = maxTables;
        MaxCellsPerRow = maxCellsPerRow;
        MaxValueBytes = maxValueBytes;
        MaxDiagnostics = maxDiagnostics;
    }

    /// <summary>Maximum size of the summary file.</summary>
    public long MaxInputBytes { get; }

    /// <summary>Maximum number of dictionary entries (column names and values).</summary>
    public int MaxAtoms { get; }

    /// <summary>Maximum number of distinct rows.</summary>
    public int MaxRows { get; }

    /// <summary>Maximum number of distinct tables.</summary>
    public int MaxTables { get; }

    /// <summary>Maximum number of cells in one row.</summary>
    public int MaxCellsPerRow { get; }

    /// <summary>Maximum decoded size of one value.</summary>
    public int MaxValueBytes { get; }

    /// <summary>Maximum number of diagnostics kept.</summary>
    public int MaxDiagnostics { get; }
}

/// <summary>Raised when a Thunderbird summary file is not valid Mork data.</summary>
public sealed class ThunderbirdSummaryFormatException : FormatException {
    internal ThunderbirdSummaryFormatException(string message, long offset, int line)
        : base(string.Concat(message, " (byte ", offset.ToString(CultureInfo.InvariantCulture),
            ", line ", line.ToString(CultureInfo.InvariantCulture), ")")) {
        Offset = offset;
        Line = line;
    }

    /// <summary>Byte offset where parsing stopped.</summary>
    public long Offset { get; }

    /// <summary>One-based line where parsing stopped.</summary>
    public int Line { get; }
}
