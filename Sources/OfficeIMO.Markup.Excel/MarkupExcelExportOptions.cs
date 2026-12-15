using OfficeIMO.Excel;

namespace OfficeIMO.Markup.Excel;

/// <summary>Controls conversion of an Office Markup document to an Excel workbook.</summary>
/// <remarks>
/// The output file rules of <c>SaveAsExcel</c> come from <see cref="Save"/>, so <see cref="OfficeOutputOptions.FileConflict"/> and
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> keep their defaults here. The conversion reports no progress and formats no
/// culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
public sealed class MarkupExcelExportOptions : OfficeOutputOptions {
    /// <summary>Save options used by <c>SaveAsExcel</c>. Null uses the Excel defaults, following this conversion's loss policy.</summary>
    public ExcelSaveOptions? Save { get; set; }
    /// <summary>Whether non-tabular Markdown should be included as worksheet text.</summary>
    public bool IncludeMarkdownAsWorksheetText { get; set; } = true;
    /// <summary>Worksheet name used when the markup does not provide one.</summary>
    public string DefaultSheetName { get; set; } = "Sheet1";
    /// <summary>Default one-based row for chart placement.</summary>
    public int DefaultChartRow { get; set; } = 2;
    /// <summary>Default one-based column for chart placement.</summary>
    public int DefaultChartColumn { get; set; } = 5;
    /// <summary>Default rendered chart width in pixels.</summary>
    public int DefaultChartWidthPixels { get; set; } = 640;
    /// <summary>Default rendered chart height in pixels.</summary>
    public int DefaultChartHeightPixels { get; set; } = 360;
    /// <summary>Whether converted worksheet columns should be auto-fitted.</summary>
    public bool AutoFitColumns { get; set; } = true;
    /// <summary>Whether table header rows should be frozen.</summary>
    public bool FreezeTableHeaderRows { get; set; } = true;
    /// <summary>Whether worksheet gridlines should be hidden.</summary>
    public bool HideGridlines { get; set; } = true;
    /// <summary>Whether Markdown headings should receive worksheet heading styles.</summary>
    public bool StyleMarkdownHeadings { get; set; } = true;
    /// <summary>Whether charts should receive the standard OfficeIMO style.</summary>
    public bool StyleCharts { get; set; } = true;

    /// <summary>Creates an independent copy of these settings.</summary>
    public MarkupExcelExportOptions Clone() => (MarkupExcelExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new MarkupExcelExportOptions {
            Save = Save?.Clone(),
            IncludeMarkdownAsWorksheetText = IncludeMarkdownAsWorksheetText,
            DefaultSheetName = DefaultSheetName,
            DefaultChartRow = DefaultChartRow,
            DefaultChartColumn = DefaultChartColumn,
            DefaultChartWidthPixels = DefaultChartWidthPixels,
            DefaultChartHeightPixels = DefaultChartHeightPixels,
            AutoFitColumns = AutoFitColumns,
            FreezeTableHeaderRows = FreezeTableHeaderRows,
            HideGridlines = HideGridlines,
            StyleMarkdownHeadings = StyleMarkdownHeadings,
            StyleCharts = StyleCharts
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Markup to Excel");
        if (Progress != null) throw new ArgumentException("Markup to Excel reports no progress, so Progress must stay null.", nameof(Progress));
        if (FileConflict != OfficeFileConflictPolicy.Replace) throw new ArgumentException("Set FileConflict on the Excel save options in Save.", nameof(FileConflict));
        if (HasMaxOutputBytes) throw new ArgumentException("Set MaxOutputBytes on the Excel save options in Save.", nameof(MaxOutputBytes));
    }

    /// <summary>The validated copy one conversion works on.</summary>
    internal static MarkupExcelExportOptions CreateEffective(MarkupExcelExportOptions? options) {
        MarkupExcelExportOptions effective = options?.Clone() ?? new MarkupExcelExportOptions();
        effective.Validate();
        return effective;
    }
}
