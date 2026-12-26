namespace OfficeIMO.Email.Store;

/// <summary>Bounds applied while reading a Thunderbird summary (<c>.msf</c>) file.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ThunderbirdSummaryLoadOptions {
    internal static ThunderbirdSummaryLoadOptions Defaults { get; } = new ThunderbirdSummaryLoadOptions();

    /// <summary>Maximum size of the summary file.</summary>
    public long MaxInputBytes { get; set; } = 512L * 1024 * 1024;

    /// <summary>Maximum number of dictionary entries (column names and values).</summary>
    public int MaxAtoms { get; set; } = 4_000_000;

    /// <summary>Maximum number of distinct rows.</summary>
    public int MaxRows { get; set; } = 2_000_000;

    /// <summary>Maximum number of distinct tables.</summary>
    public int MaxTables { get; set; } = 10_000;

    /// <summary>Maximum number of cells in one row.</summary>
    public int MaxCellsPerRow { get; set; } = 512;

    /// <summary>Maximum decoded size of one value.</summary>
    public int MaxValueBytes { get; set; } = 1024 * 1024;

    /// <summary>Maximum number of diagnostics kept.</summary>
    public int MaxDiagnostics { get; set; } = 1_000;

    /// <summary>Receives the load report once for each load that succeeds, also when nothing was found.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    internal ThunderbirdSummaryLoadOptions Validated() {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxInputBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxAtoms);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRows);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTables);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxCellsPerRow);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxValueBytes);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxDiagnostics);
        return this;
    }
}
