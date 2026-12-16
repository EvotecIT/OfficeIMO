using System.Management.Automation;
using OfficeIMO.Drawing;
using OfficeIMO;
using PSWriteOffice.Foundation;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Pdf;

namespace PSWriteOffice.Cmdlets.Excel;

/// <summary>Creates discoverable Excel-to-PDF conversion options for Convert-OfficeDocument -To Pdf.</summary>
/// <example>
/// <summary>Convert chosen sheets to PDF</summary>
/// <code>$pdf = New-OfficeExcelPdfOptions -Sheet Summary, Orders -WorksheetFeatures PrintAreas, PageSetup, CellStyles, ColumnWidths, RowHeights
/// Convert-OfficeDocument -Path .\Reports\Q3-Sales.xlsx -OutputPath .\Reports\Q3-Sales.pdf -Options $pdf</code>
/// <para>Converts only the Summary and Orders sheets, honouring the print areas, page setup, cell styles and sizes set in the workbook and ignoring the rest.</para>
/// </example>
/// <example>
/// <summary>Convert a folder of reports with page setup</summary>
/// <code>$pdf = New-OfficeExcelPdfOptions -PageSize A4 -MarginLeft 1.5cm -MarginRight 1.5cm
/// Get-ChildItem -Path .\Reports -Filter *.xlsx |
///     Convert-OfficeDocument -To Pdf -OutputDirectory .\Pdf -Options $pdf</code>
/// <para>Converts every workbook in the folder to A4 PDFs; every worksheet feature, such as page setup, headers and repeated titles, is honoured by default.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeExcelPdfOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(ExcelPdfExportOptions))]
public sealed class NewOfficeExcelPdfOptionsCommand : PSCmdlet {
    /// <summary>Underlying low-level OfficeIMO PDF options.</summary>
    [Parameter(ParameterSetName = "Default")]
    public OfficeIMO.Pdf.PdfCreateOptions? PdfOptions { get; set; }

    /// <summary>Default font family used when the workbook does not specify one.</summary>
    [Parameter(ParameterSetName = "Default")]
    public string? Font { get; set; }

    /// <summary>PDF page size.</summary>
    [Parameter(ParameterSetName = "Default")]
    [OfficePageSizeTransformation]
    [ArgumentCompleter(typeof(OfficePdfPageSizeArgumentCompleter))]
    public OfficePageSize? PageSize { get; set; }

    /// <summary>Left page margin in PDF points.</summary>
    [Parameter(ParameterSetName = "Default")]
    [OfficeLengthTransformation]
    public OfficeLength? MarginLeft { get; set; }

    /// <summary>Top page margin in PDF points.</summary>
    [Parameter(ParameterSetName = "Default")]
    [OfficeLengthTransformation]
    public OfficeLength? MarginTop { get; set; }

    /// <summary>Right page margin in PDF points.</summary>
    [Parameter(ParameterSetName = "Default")]
    [OfficeLengthTransformation]
    public OfficeLength? MarginRight { get; set; }

    /// <summary>Bottom page margin in PDF points.</summary>
    [Parameter(ParameterSetName = "Default")]
    [OfficeLengthTransformation]
    public OfficeLength? MarginBottom { get; set; }

    /// <summary>Controls how worksheet content is laid out on PDF pages.</summary>
    [Parameter(ParameterSetName = "Default")]
    public ExcelPdfWorksheetLayoutMode? WorksheetLayout { get; set; }

    /// <summary>Worksheet names, wildcard patterns or one-based positions. Live worksheet inputs are captured by name for reusable saved conversions.</summary>
    [Parameter(ParameterSetName = "Default")]
    [OfficeSheetTransformation]
    public OfficeSheetSelector[]? Sheet { get; set; }

    /// <summary>
    /// Worksheet features honoured in the PDF: sheet visibility, print areas, page setup, print titles, page breaks,
    /// headers and footers, cell styles, hyperlinks, images, charts, merged cells, column widths, row heights and hidden
    /// rows and columns. Defaults to All; pass a comma-separated list such as CellStyles, Images to honour only those.
    /// </summary>
    [Parameter(ParameterSetName = "Default")]
    public ExcelPdfWorksheetFeatures WorksheetFeatures { get; set; }

    /// <summary>Chart visual style override.</summary>
    [Parameter(ParameterSetName = "Default")]
    public OfficeChartStyle? ChartStyle { get; set; }

    /// <summary>Chart layout override.</summary>
    [Parameter(ParameterSetName = "Default")]
    public OfficeChartLayout? ChartLayout { get; set; }

    /// <summary>Include worksheet row and column headings.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter IncludeSheetHeadings { get; set; }

    /// <summary>Number of leading rows treated as headers.</summary>
    [Parameter(ParameterSetName = "Default")]
    [ValidateRange(0, int.MaxValue)]
    public int? HeaderRowCount { get; set; }

    /// <summary>Maximum worksheet rows to read and render.</summary>
    [Parameter(ParameterSetName = "Default")]
    [ValidateRange(1, int.MaxValue)]
    public int? MaxRowsPerSheet { get; set; }

    /// <summary>How much of each worksheet is read. Bounded reads values and direct cell styles only through MaxRowsPerSheet, for large workbooks.</summary>
    [Parameter(ParameterSetName = "Default")]
    public ExcelPdfWorksheetRead? WorksheetRead { get; set; }

    /// <summary>Text used when a worksheet cell is empty.</summary>
    [Parameter(ParameterSetName = "Default")]
    public string? EmptyCellText { get; set; }

    /// <summary>Allow embedding fonts discovered on the current system.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter AllowSystemFontEmbedding { get; set; }

    /// <summary>Allow embedding installed fonts selected by a trusted workbook. System-font embedding must also be enabled.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter AllowDocumentFontEmbedding { get; set; }

    /// <summary>Chart handling: Strict (default) skips charts with formatting that cannot be drawn exactly; BestEffort draws the closest approximation and reports chart-approximation warnings.</summary>
    [Parameter(ParameterSetName = "Default")]
    public OfficeChartFidelity? ChartFidelity { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new ExcelPdfExportOptions();
        if (PdfOptions != null) options.PdfOptions = PdfOptions.Clone();
        if (!string.IsNullOrWhiteSpace(Font)) options.PdfOptions.FontFamily = Font;
        if (PageSize.HasValue) options.PageSize = PageSize.Value;
        if (HasMargins()) {
            OfficeInsets defaults = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Inches(1));
            options.Margins = new OfficeInsets(
                MarginLeft.HasValue ? MarginLeft.Value : defaults.Left,
                MarginTop.HasValue ? MarginTop.Value : defaults.Top,
                MarginRight.HasValue ? MarginRight.Value : defaults.Right,
                MarginBottom.HasValue ? MarginBottom.Value : defaults.Bottom);
        }
        if (WorksheetLayout.HasValue) options.WorksheetLayout = WorksheetLayout.Value;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(WorksheetFeatures))) options.WorksheetFeatures = WorksheetFeatures;

        if (ChartStyle != null) options.ChartRendering.Style = ChartStyle;
        if (ChartLayout != null) options.ChartRendering.Layout = ChartLayout;
        if (ChartFidelity.HasValue) options.ChartRendering.Fidelity = ChartFidelity.Value;
        SetBoundSwitch(nameof(IncludeSheetHeadings), IncludeSheetHeadings, value => options.IncludeSheetHeadings = value);
        if (HeaderRowCount.HasValue) options.HeaderRowCount = HeaderRowCount.Value;
        if (MaxRowsPerSheet.HasValue) options.MaxRowsPerSheet = MaxRowsPerSheet.Value;
        if (WorksheetRead.HasValue) options.WorksheetRead = WorksheetRead.Value;
        if (EmptyCellText != null) options.EmptyCellText = EmptyCellText;
        SetBoundSwitch(nameof(AllowSystemFontEmbedding), AllowSystemFontEmbedding, value => options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding = value);
        SetBoundSwitch(nameof(AllowDocumentFontEmbedding), AllowDocumentFontEmbedding, value => options.PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding = value);
        options.Sheets = Sheet?.Select(selector => new OfficeSheetSelector(selector.Name, selector.Position)).ToArray();
        WriteObject(options);
    }

    private bool HasMargins() => MarginLeft.HasValue || MarginTop.HasValue || MarginRight.HasValue || MarginBottom.HasValue;
    private void SetBoundSwitch(string name, SwitchParameter value, System.Action<bool> setter) {
        if (MyInvocation.BoundParameters.ContainsKey(name)) setter(value.IsPresent);
    }
}
