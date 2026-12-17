namespace OfficeIMO.Reader.Jupyter;

/// <summary>Controls bounded Jupyter Notebook projection.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderJupyterOptions {
    /// <summary>Gets or sets whether code cells are included. Default: true.</summary>
    public bool IncludeCodeCells { get; set; } = true;

    /// <summary>Gets or sets whether text-like code outputs are included. Default: true.</summary>
    public bool IncludeOutputs { get; set; } = true;

    /// <summary>Gets or sets the maximum cells inspected. Default: 10,000.</summary>
    public int MaxCells { get; set; } = 10_000;

    /// <summary>Gets or sets the maximum outputs inspected per code cell. Default: 100.</summary>
    public int MaxOutputsPerCell { get; set; } = 100;

    /// <summary>Gets or sets the maximum source characters retained per cell. Default: 1,000,000.</summary>
    public int MaxCellCharacters { get; set; } = 1_000_000;

    /// <summary>Gets or sets the maximum output characters retained per cell. Default: 100,000.</summary>
    public int MaxOutputCharactersPerCell { get; set; } = 100_000;

    internal ReaderJupyterOptions CloneValidated() {
        if (MaxCells < 1 || MaxCells > 100_000) throw new ArgumentOutOfRangeException(nameof(MaxCells));
        ArgumentOutOfRangeException.ThrowIfNegative(MaxOutputsPerCell);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(MaxOutputsPerCell, 10_000);
        if (MaxCellCharacters < 1 || MaxCellCharacters > 16_000_000) throw new ArgumentOutOfRangeException(nameof(MaxCellCharacters));
        ArgumentOutOfRangeException.ThrowIfNegative(MaxOutputCharactersPerCell);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(MaxOutputCharactersPerCell, 16_000_000);
        return new ReaderJupyterOptions {
            IncludeCodeCells = IncludeCodeCells,
            IncludeOutputs = IncludeOutputs,
            MaxCells = MaxCells,
            MaxOutputsPerCell = MaxOutputsPerCell,
            MaxCellCharacters = MaxCellCharacters,
            MaxOutputCharactersPerCell = MaxOutputCharactersPerCell
        };
    }
}
