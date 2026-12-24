namespace OfficeIMO.Excel.OpenDocument;

/// <summary>Controls bounded OpenDocument spreadsheet (ODS) to Excel conversion, including the limits that guard expanding repeated ODS rows and cells.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> decides what happens to content the target format cannot hold, approximations included.
/// <see cref="OfficeOutputOptions.FileConflict"/> and <see cref="OfficeOutputOptions.MaxOutputBytes"/> apply when the call writes a file or
/// stream. The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/> and
/// <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OdsExcelExportOptions : OfficeOutputOptions {
    /// <summary>Copy the basic font, fill, and number-format subset exposed by both typed models.</summary>
    public bool IncludeBasicStyles { get; set; } = true;
    /// <summary>Maximum number of cells that conversion may materialize, including covered cells created by merges.</summary>
    /// <remarks>
    /// Repeats of a cell also share a budget of 64 characters for each allowed cell, never less than 64 million in total, so a small file
    /// cannot repeat one long cell or note into gigabytes of content. The first copy of every cell is always converted.
    /// </remarks>
    public long MaxCells { get; set; } = 1_000_000;
    /// <summary>Maximum number of individual row-height or hidden-row layouts materialized from an ODS sheet.</summary>
    public int MaxRowLayoutRows { get; set; } = 4096;
    /// <summary>Maximum XLSX row index produced from an ODS sheet.</summary>
    public int MaxRows { get; set; } = 1_048_576;
    /// <summary>Maximum XLSX column index produced from an ODS sheet.</summary>
    public int MaxColumns { get; set; } = 16_384;

    /// <summary>Creates an independent copy of these settings.</summary>
    public OdsExcelExportOptions Clone() => (OdsExcelExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OdsExcelExportOptions {
            IncludeBasicStyles = IncludeBasicStyles,
            MaxCells = MaxCells,
            MaxRowLayoutRows = MaxRowLayoutRows,
            MaxRows = MaxRows,
            MaxColumns = MaxColumns
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("ODS to Excel");
        if (Progress != null) throw new ArgumentException("ODS to Excel conversion reports no progress, so Progress must stay null.", nameof(Progress));
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxCells, 1);
        if (MaxRowLayoutRows < 1 || MaxRowLayoutRows > 1_048_576)
            throw new ArgumentOutOfRangeException(nameof(MaxRowLayoutRows));
        if (MaxRows < 1 || MaxRows > 1_048_576) throw new ArgumentOutOfRangeException(nameof(MaxRows));
        if (MaxColumns < 1 || MaxColumns > 16_384) throw new ArgumentOutOfRangeException(nameof(MaxColumns));
    }

    internal static OdsExcelExportOptions CreateEffective(OdsExcelExportOptions? options) {
        OdsExcelExportOptions effective = options?.Clone() ?? new OdsExcelExportOptions();
        effective.Validate();
        return effective;
    }
}
