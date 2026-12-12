using OfficeIMO.Pdf.Excel;
using System.Globalization;
using System.Management.Automation;
using OfficeIMO.Excel;
using OfficeIMO;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Creates discoverable PDF-table-to-Excel reconstruction settings.</summary>
/// <example><summary>Import PDF tables using British number and date parsing.</summary>
/// <code>$options = New-OfficePdfExcelOptions -Culture en-GB
/// Convert-OfficeDocument -Path ./Tables.pdf -To Excel -OutputPath ./Tables.xlsx -Options $options</code></example>
/// <example><summary>Keep values as text and disable fitted widths.</summary>
/// <code>$options = New-OfficePdfExcelOptions -TypedColumns None -NoAutoFit
/// Convert-OfficeDocument -Path ./Tables.pdf -To Excel -OutputPath ./Text.xlsx -Options $options</code></example>
[Cmdlet(VerbsCommon.New, "OfficePdfExcelOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(PdfExcelExportOptions))]
public sealed class NewOfficePdfExcelOptionsCommand : OfficeCmdlet {
    /// <summary>Maximum body rows imported per detected table; omit to import all rows.</summary>
    [Parameter(ParameterSetName = "Default")] [ValidateRange(1, int.MaxValue)] public int? MaxRows { get; set; }
    /// <summary>Prefix for generated worksheet names.</summary>
    [Parameter] public string? SheetNamePrefix { get; set; }
    /// <summary>Prefix for generated Excel table names.</summary>
    [Parameter] public string? TableNamePrefix { get; set; }
    /// <summary>Excel table style.</summary>
    [Parameter] public ExcelTableStyle? TableStyle { get; set; }
    /// <summary>Exclude table-scoped AutoFilters.</summary>
    [Parameter] public SwitchParameter NoAutoFilter { get; set; }
    /// <summary>Keep native widths without fitting worksheet columns.</summary>
    [Parameter] public SwitchParameter NoAutoFit { get; set; }
    /// <summary>Column kinds written as typed cells: Numbers, Booleans, DatesAndTimes, Percentages, All (default) or None to keep every value as text.</summary>
    [Parameter] public PdfExcelTypedColumns TypedColumns { get; set; }
    /// <summary>Culture used for numeric parsing; defaults to the current culture.</summary>
    [Parameter, ValidateNotNull] public CultureInfo Culture { get; set; } = CultureInfo.CurrentCulture;
    /// <summary>Keep table segments on separate worksheets instead of merging across pages.</summary>
    [Parameter] public SwitchParameter NoPageContinuationMerge { get; set; }
    /// <summary>Retain repeated body header rows in merged table segments.</summary>
    [Parameter] public SwitchParameter KeepRepeatedHeaderRows { get; set; }
    /// <summary>Maximum table segments merged into one table.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaximumContinuationSegments { get; set; }
    /// <summary>Physical geometry tolerance for page continuations; bare numbers mean points.</summary>
    [Parameter, OfficeLengthTransformation] public OfficeLength? ContinuationGeometryTolerance { get; set; }
    /// <summary>Worksheet name used when no tables are detected.</summary>
    [Parameter] public string? EmptyWorkbookSheetName { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new PdfExcelExportOptions();
        Apply(nameof(NoAutoFilter), value => options.IncludeAutoFilter = !value);
        Apply(nameof(NoAutoFit), value => options.AutoFitColumns = !value);
        if (MyInvocation.BoundParameters.ContainsKey(nameof(TypedColumns))) options.TypedColumns = TypedColumns;
        options.MaxRows = MaxRows ?? options.MaxRows;
        if (SheetNamePrefix != null) options.SheetNamePrefix = SheetNamePrefix;
        if (TableNamePrefix != null) options.TableNamePrefix = TableNamePrefix;
        if (TableStyle.HasValue) options.TableStyle = TableStyle.Value;
        options.NumericCulture = (CultureInfo)Culture.Clone();
        options.TableContinuation = PdfTableContinuation.Create(options.TableContinuation, !BoundSwitch(nameof(NoPageContinuationMerge)),
            !BoundSwitch(nameof(KeepRepeatedHeaderRows)), MaximumContinuationSegments, ContinuationGeometryTolerance);
        if (EmptyWorkbookSheetName != null) options.EmptyWorkbookSheetName = EmptyWorkbookSheetName;
        WriteObject(options);
    }

    private void Apply(string name, System.Action<bool> setter) {
        if (BoundSwitch(name) is bool value) setter(value);
    }
}
