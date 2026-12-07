namespace OfficeIMO.IWork;

/// <summary>Operation-level limits for template-free native Numbers creation.</summary>
[PowerForge.Fluent.Fluent]
public sealed class IWorkNumbersSaveOptions {
    /// <summary>Gets or sets the maximum sheet count.</summary>
    public int MaxSheets { get; set; } = 1_024;
    /// <summary>Gets or sets the maximum combined table count.</summary>
    public int MaxTables { get; set; } = 1_024;
    /// <summary>Gets or sets the maximum combined grid positions, including unset empty cells.</summary>
    public int MaxTableCells { get; set; } = 65_536;
    /// <summary>Gets or sets the maximum combined UTF-16 length of sheet/table names and cell text.</summary>
    public int MaxTextCharacters { get; set; } = 8_000_000;
    /// <summary>Gets or sets the maximum encoded package and intermediate archive size.</summary>
    public int MaxPackageBytes { get; set; } = 64 * 1024 * 1024;

    internal IWorkNumbersSaveOptions Snapshot() {
        var copy = new IWorkNumbersSaveOptions { MaxSheets = MaxSheets, MaxTables = MaxTables,
            MaxTableCells = MaxTableCells, MaxTextCharacters = MaxTextCharacters,
            MaxPackageBytes = MaxPackageBytes };
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxSheets, nameof(MaxSheets));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxTables, nameof(MaxTables));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxTableCells, nameof(MaxTableCells));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxTextCharacters, nameof(MaxTextCharacters));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxPackageBytes, nameof(MaxPackageBytes));
        return copy;
    }
}
