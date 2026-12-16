using System.Collections;
using System.Globalization;
using System.Management.Automation;
using System.Security;
using OfficeIMO;
using OfficeIMO.Excel;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;
using PSWriteOffice.Services.Excel;

namespace PSWriteOffice.Cmdlets.Excel;

/// <summary>Adds slicer or timeline binding metadata for a pivot table, or a slicer that filters an Excel table.</summary>
/// <example>
/// <summary>Add a slicer for a pivot field</summary>
/// <code>Open-OfficeExcel -Path .\Reports\Sales-2026.xlsx {
///     ExcelSlicer -Name RegionSlicer -SourceName Region -PivotTable SalesPivot
/// }</code>
/// <para>Adds slicer metadata for the Region field of the SalesPivot pivot table.</para>
/// </example>
/// <example>
/// <summary>Add a timeline for order dates</summary>
/// <code>Open-OfficeExcel -Path .\Reports\Sales-2026.xlsx {
///     ExcelSlicer -Name OrderDateTimeline -SourceName OrderDate -PivotTable SalesPivot -Timeline
/// }</code>
/// <para>Adds timeline metadata for the OrderDate field so readers can filter the pivot table by period in Excel.</para>
/// </example>
/// <example>
/// <summary>Add a slicer that filters a table</summary>
/// <code>Open-OfficeExcel -Path .\Reports\Sales-2026.xlsx {
///     ExcelSlicer -Table Sales -SourceName Region -Sheet Dashboard -Row 2 -Column 8
/// }</code>
/// <para>Places a Region slicer on the Dashboard sheet; choosing regions in Excel filters the Sales table.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeExcelSlicer", DefaultParameterSetName = "Default")]
[Alias("ExcelSlicer")]
[OutputType(typeof(ExcelPivotInteractionInfo), typeof(ExcelPackagePartInfo))]
public sealed class AddOfficeExcelSlicerCommand : PSCmdlet {
    /// <summary>Caller-owned workbook; omission uses the enclosing Excel content block.</summary>
    [Parameter(ParameterSetName = "Default", ValueFromPipeline = true)]
    [Parameter(ParameterSetName = "Table", ValueFromPipeline = true)]
    public ExcelDocument? Document { get; set; }

    /// <summary>Slicer cache name, or for a table slicer the slicer name (generated when omitted).</summary>
    [Parameter(ParameterSetName = "Default", Mandatory = true)]
    [Parameter(ParameterSetName = "Table")]
    public string Name { get; set; } = null!;

    /// <summary>Source field, table column, or pivot field name.</summary>
    [Parameter(ParameterSetName = "Default")]
    [Parameter(ParameterSetName = "Table", Mandatory = true)]
    public string? SourceName { get; set; }

    /// <summary>Excel table the slicer filters.</summary>
    [Parameter(ParameterSetName = "Table", Mandatory = true)]
    public string Table { get; set; } = null!;

    /// <summary>Worksheet that shows the table slicer: a name, one-based position or native worksheet object.</summary>
    [Parameter(ParameterSetName = "Table", Mandatory = true)]
    [OfficeSheetTransformation]
    public OfficeSheetSelector Sheet { get; set; } = null!;

    /// <summary>One-based row of the slicer's top-left corner.</summary>
    [Parameter(ParameterSetName = "Table")]
    public int Row { get; set; } = 1;

    /// <summary>One-based column of the slicer's top-left corner.</summary>
    [Parameter(ParameterSetName = "Table")]
    public int Column { get; set; } = 1;

    /// <summary>Slicer header text; the column name when omitted.</summary>
    [Parameter(ParameterSetName = "Table")]
    public string? Caption { get; set; }

    /// <summary>Native pivot table whose data or entire range is targeted.</summary>
    [Parameter(ParameterSetName = "Default")]
    public string? PivotTable { get; set; }

    /// <summary>Caller-supplied slicer cache XML. When provided, OfficeIMO preserves it within its pivot-interaction metadata envelope.</summary>
    [Parameter(ParameterSetName = "Default")]
    public string? Xml { get; set; }

    /// <summary>Creates timeline metadata instead of a standard slicer.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter Timeline { get; set; }

    /// <summary>Emits the native result after the operation.</summary>
    [Parameter(ParameterSetName = "Default")]
    [Parameter(ParameterSetName = "Table")]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var document = ExcelCommandTargets.Document(Document);
        if (ParameterSetName == "Table") {
            var slicer = document.AddSlicer(Table, SourceName!, Sheet.Resolve(document.Sheets, s => s.Name).Name, new ExcelSlicerViewOptions { Name = Name, Row = Row, Column = Column, Caption = Caption });
            if (PassThru) WriteObject(slicer);
            return;
        }
        object result = Timeline ? document.AddWorkbookTimelineCache(new ExcelTimelineCacheOptions { Name = Name, SourceName = SourceName, PivotTableName = PivotTable, Xml = Xml }) : document.AddWorkbookSlicerCache(new ExcelSlicerCacheOptions { Name = Name, SourceName = SourceName, PivotTableName = PivotTable, Xml = Xml });
        if (PassThru) WriteObject(result);
    }

}
