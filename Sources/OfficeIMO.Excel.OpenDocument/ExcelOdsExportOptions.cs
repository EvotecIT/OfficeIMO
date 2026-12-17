namespace OfficeIMO.Excel.OpenDocument;

/// <summary>Controls bounded Excel to OpenDocument spreadsheet (ODS) conversion.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> decides what happens to content the target format cannot hold, approximations included.
/// <see cref="OfficeOutputOptions.FileConflict"/> and <see cref="OfficeOutputOptions.MaxOutputBytes"/> apply when the call writes a file or
/// stream. The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/> and
/// <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class ExcelOdsExportOptions : OfficeOutputOptions {
    /// <summary>Copy the basic font, fill, and number-format subset exposed by both typed models.</summary>
    public bool IncludeBasicStyles { get; set; } = true;
    /// <summary>Maximum number of cells that conversion may materialize, including covered cells created by merges.</summary>
    public long MaxCells { get; set; } = 1_000_000;
    /// <summary>Maximum row index carried into the ODS sheet; content below it is reported as skipped.</summary>
    public int MaxRows { get; set; } = 1_048_576;
    /// <summary>Maximum column index carried into the ODS sheet; content to the right of it is reported as skipped.</summary>
    public int MaxColumns { get; set; } = 16_384;

    /// <summary>Creates an independent copy of these settings.</summary>
    public ExcelOdsExportOptions Clone() => (ExcelOdsExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ExcelOdsExportOptions {
            IncludeBasicStyles = IncludeBasicStyles,
            MaxCells = MaxCells,
            MaxRows = MaxRows,
            MaxColumns = MaxColumns
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Excel to ODS");
        if (Progress != null) throw new ArgumentException("Excel to ODS conversion reports no progress, so Progress must stay null.", nameof(Progress));
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxCells, 1);
        if (MaxRows < 1 || MaxRows > 1_048_576) throw new ArgumentOutOfRangeException(nameof(MaxRows));
        if (MaxColumns < 1 || MaxColumns > 16_384) throw new ArgumentOutOfRangeException(nameof(MaxColumns));
    }

    internal static ExcelOdsExportOptions CreateEffective(ExcelOdsExportOptions? options) {
        ExcelOdsExportOptions effective = options?.Clone() ?? new ExcelOdsExportOptions();
        effective.Validate();
        return effective;
    }
}
