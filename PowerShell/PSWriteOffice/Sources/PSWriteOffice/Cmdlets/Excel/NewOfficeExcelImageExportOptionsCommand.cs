using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Excel;
using PSWriteOffice.Cmdlets.Imaging;
using OfficeIMO.Drawing;

namespace PSWriteOffice.Cmdlets.Excel;

/// <summary>Creates Excel rendering settings for Export-OfficeDocumentImage and ConvertTo-OfficeDocumentImage.</summary>
/// <example>
/// <summary>Render a sheet with gridlines</summary>
/// <code>$image = New-OfficeExcelImageExportOptions -ShowGridlines
/// Export-OfficeDocumentImage -Path .\Reports\Q3-Sales.xlsx -Sheet Summary -OutputPath .\Images\Q3-Summary.png -Options $image</code>
/// <para>Renders the Summary sheet to PNG with gridlines shown.</para>
/// </example>
/// <example>
/// <summary>Render dashboard sheets for a status page</summary>
/// <code>$image = New-OfficeExcelImageExportOptions -Content Charts, Images, ConditionalFormatting
/// Export-OfficeDocumentImage -Path .\Reports\Operations.xlsx -Sheet Dashboard -OutputDirectory .\Site\Images -Scale 2 -Options $image</code>
/// <para>Renders the dashboard at double scale with charts and images, so the PNG stays sharp when embedded in a web page.</para>
/// </example>
/// <example>
/// <summary>Render print areas, split at manual page breaks, including hidden sheets</summary>
/// <code>$image = New-OfficeExcelImageExportOptions -Scope PrintArea -PageBreaks Manual -HiddenContent Sheets
/// Export-OfficeDocumentImage -Path .\Reports\Operations.xlsx -OutputDirectory .\Print -Options $image</code>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeExcelImageExportOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(ExcelImageExportOptions))]
public sealed class NewOfficeExcelImageExportOptionsCommand : OfficeImageOptionsCommandBase<ExcelImageExportOptions> {
    /// <summary>Renders worksheet gridlines; explicit false hides them.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter ShowGridlines { get; set; }

    /// <summary>Worksheet parts to draw: Images, Charts, DrawingObjects, ConditionalFormatting, HyperlinkHints, CommentBodies and HeaderFooterWorkbookPath. Defaults to Default (all but comment bodies and the workbook path).</summary>
    [Parameter(ParameterSetName = "Default")]
    public ExcelImageExportContent Content { get; set; }

    /// <summary>Hidden content to render: RowsAndColumns, Sheets or All. Defaults to None.</summary>
    [Parameter(ParameterSetName = "Default")]
    public ExcelHiddenContent HiddenContent { get; set; }

    /// <summary>What each sheet image covers: UsedRange (default) or PrintArea. Export-OfficeDocumentImage -Range selects a range.</summary>
    [Parameter(ParameterSetName = "Default")]
    public ExcelImageExportScope? Scope { get; set; }

    /// <summary>Manual splits each sheet into separate images at its manual page breaks. Defaults to None.</summary>
    [Parameter(ParameterSetName = "Default")]
    public ExcelImageExportPageBreaks? PageBreaks { get; set; }

    /// <summary>Maximum worksheet cells materialized for one visual snapshot.</summary>
    [Parameter(ParameterSetName = "Default")]
    [ValidateRange(1, int.MaxValue)]
    public int? MaxRenderedCells { get; set; }

    /// <summary>Chart handling: Strict (default) skips charts with formatting that cannot be drawn exactly; BestEffort draws the closest approximation and reports chart-approximation warnings.</summary>
    [Parameter(ParameterSetName = "Default")]
    public OfficeChartFidelity? ChartFidelity { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new ExcelImageExportOptions();
        ApplyCommon(options);
        if (IsBound(nameof(ShowGridlines))) options.Gridlines = ShowGridlines.IsPresent ? ExcelImageExportOptions.DefaultGridlineColor : null;
        if (IsBound(nameof(Content))) options.Content = Content;
        if (IsBound(nameof(HiddenContent))) options.HiddenContent = HiddenContent;
        if (Scope.HasValue) options.Scope = Scope.Value;
        if (PageBreaks.HasValue) options.PageBreaks = PageBreaks.Value;
        if (MaxRenderedCells.HasValue) options.MaxRenderedCells = MaxRenderedCells.Value;
        if (ChartFidelity.HasValue) options.ChartRendering.Fidelity = ChartFidelity.Value;
        WriteObject(options);
    }
}
