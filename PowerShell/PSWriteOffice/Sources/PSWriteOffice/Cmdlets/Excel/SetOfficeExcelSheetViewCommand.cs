using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Excel;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Excel;

namespace PSWriteOffice.Cmdlets.Excel;

/// <summary>Sets frozen or split panes, gridlines, direction, zoom and view mode for a worksheet.</summary>
/// <para>Omitted settings keep their values; explicitly false switches reverse their setting.
/// Set both frozen dimensions to zero to unfreeze the sheet, and both split sizes to zero to remove a split.</para>
/// <example><summary>Keep report headers and labels visible.</summary>
/// <code>ExcelSheet 'Dashboard' { Set-OfficeExcelSheetView -FreezeRows 3 -FreezeColumns 1 -NoGridlines -Zoom 85 }</code></example>
/// <example>
/// <summary>Freeze the header row</summary>
/// <code>Open-OfficeExcel -Path .\Reports\Q3-Sales.xlsx {
///     ExcelSheet 'Orders' {
///         Set-OfficeExcelSheetView -FreezeRows 1
///     }
/// }</code>
/// <para>Keeps the first row visible while scrolling the Orders sheet.</para>
/// </example>
/// <example>
/// <summary>Set up a dashboard view</summary>
/// <code>New-OfficeExcel -Path .\Reports\Operations.xlsx {
///     ExcelSheet 'Dashboard' {
///         ExcelTable (Import-OfficeCsv -Path .\Data\Site-Kpis.csv) -Address A3
///         Set-OfficeExcelSheetView -FreezeRows 3 -FreezeColumns 1 -NoGridlines -Zoom 85
///     }
/// }</code>
/// <para>Hides gridlines, zooms out and freezes the title rows and the label column of the dashboard sheet.</para>
/// </example>
/// <example>
/// <summary>Split a long sheet into four panes</summary>
/// <code>Open-OfficeExcel -Path .\Reports\Inventory.xlsx {
///     ExcelSheet 'Stock' {
///         Set-OfficeExcelSheetView -SplitLeft 150pt -SplitTop 60pt -SplitTopLeftCell D5
///     }
/// }</code>
/// <para>Adds split bars 150 points from the left and 60 points from the top edge of the window, so each pane scrolls on its own.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeExcelSheetView", DefaultParameterSetName = "Default")]
[OutputType(typeof(ExcelSheet))]
public sealed class SetOfficeExcelSheetViewCommand : OfficeDocumentCmdlet<ExcelDocument> {
    /// <summary>Gets or sets a worksheet name, one-based position or native worksheet.</summary>
    [Parameter(ParameterSetName = "Default")]
    [OfficeSheetTransformation]
    public OfficeSheetSelector? Sheet { get; set; }
    /// <summary>Gets or sets the number of frozen top rows; omission preserves the current row count.</summary>
    [Parameter(ParameterSetName = "Default")]
    [ValidateRange(0, 1048575)]
    public int? FreezeRows { get; set; }
    /// <summary>Gets or sets the number of frozen left columns; omission preserves the current column count.</summary>
    [Parameter(ParameterSetName = "Default")]
    [ValidateRange(0, 16383)]
    public int? FreezeColumns { get; set; }
    /// <summary>Gets or sets the width of the left pane of a split window, row headings included, for example 150pt; zero removes the vertical split bar.</summary>
    [Parameter(ParameterSetName = "Default")]
    [OfficeLengthTransformation]
    public OfficeLength? SplitLeft { get; set; }
    /// <summary>Gets or sets the height of the top pane of a split window, column headings included, for example 60pt; zero removes the horizontal split bar.</summary>
    [Parameter(ParameterSetName = "Default")]
    [OfficeLengthTransformation]
    public OfficeLength? SplitTop { get; set; }
    /// <summary>Gets or sets the A1 address of the first visible cell in the bottom-right pane of a split window.</summary>
    [Parameter(ParameterSetName = "Default")]
    public string? SplitTopLeftCell { get; set; }
    /// <summary>Gets or sets whether gridlines are hidden; explicitly false shows them.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter NoGridlines { get; set; }
    /// <summary>Gets or sets right-to-left layout; explicitly false restores left-to-right.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter RightToLeft { get; set; }
    /// <summary>Gets or sets the current zoom percentage from 10 to 400.</summary>
    [Parameter(ParameterSetName = "Default")]
    [ValidateRange(10, 400)]
    public uint? Zoom { get; set; }
    /// <summary>Gets or sets the normal-view zoom percentage from 10 to 400.</summary>
    [Parameter(ParameterSetName = "Default")]
    [ValidateRange(10, 400)]
    public uint? ZoomNormal { get; set; }
    /// <summary>Gets or sets the worksheet view mode.</summary>
    [Parameter(ParameterSetName = "Default")]
    public ExcelWorksheetViewKind? View { get; set; }
    /// <summary>Gets or sets whether to emit the edited native worksheet.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        try {
            if (View.HasValue && !Enum.IsDefined(typeof(ExcelWorksheetViewKind), View.Value))
                throw new ArgumentOutOfRangeException(nameof(View));
            bool split = SplitLeft.HasValue || SplitTop.HasValue || SplitTopLeftCell != null;
            if (split && (FreezeRows.HasValue || FreezeColumns.HasValue)) throw new ArgumentException("Use either frozen or split panes.");
            ExcelSheet sheet = ExcelSheetResolver.ResolveTarget(this, Document, Sheet);
            bool? hidden = BoundSwitch(nameof(NoGridlines));
            bool? rightToLeft = BoundSwitch(nameof(RightToLeft));
            ExcelSheetView view = sheet.View;
            if (hidden.HasValue) view.ShowGridlines = !hidden.Value;
            if (rightToLeft.HasValue) view.RightToLeft = rightToLeft.Value;
            if (Zoom.HasValue) view.ZoomScale = Zoom;
            if (ZoomNormal.HasValue) view.ZoomScaleNormal = ZoomNormal;
            if (View.HasValue) view.Kind = View.Value;
            if (FreezeRows.HasValue || FreezeColumns.HasValue) {
                view.Freeze(FreezeRows ?? view.FrozenRows, FreezeColumns ?? view.FrozenColumns);
            }
            if (split) {
                view.Split(SplitLeft ?? OfficeLength.Zero, SplitTop ?? OfficeLength.Zero, SplitTopLeftCell);
            }
            if (PassThru) WriteObject(sheet);
        } catch (ArgumentException error) { InvalidArgument(error, Document); }
        catch (Exception error) when (error is not (PipelineStoppedException or ActionPreferenceStopException)) {
            ItemError(error, "excel-sheet-view-edit-failed", Document);
        }
    }
}
