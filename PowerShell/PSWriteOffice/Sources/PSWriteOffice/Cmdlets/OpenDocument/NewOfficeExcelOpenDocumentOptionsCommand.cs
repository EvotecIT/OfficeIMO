using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Excel.OpenDocument;

namespace PSWriteOffice.Cmdlets.OpenDocument;

/// <summary>Creates Excel/OpenDocument conversion settings.</summary>
/// <example>
///   <summary>Convert a bounded worksheet area with basic styles.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeExcelOpenDocumentOptions -IncludeBasicStyles -MaxRows 10000 -MaxColumns 100
/// ConvertTo-OfficeOpenDocument -Path .\Data.xlsx -OutputPath .\Data.ods -ExcelOptions $options</code>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeExcelOpenDocumentOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(ExcelOpenDocumentConversionOptions))]
public sealed class NewOfficeExcelOpenDocumentOptionsCommand : PSCmdlet {
    /// <summary>Whether conversion loss is reported or rejected.</summary>
    [Parameter] public OfficeLossPolicy? LossPolicy { get; set; }
    /// <summary>Copy common font, fill, and number-format styles.</summary>
    [Parameter] public SwitchParameter IncludeBasicStyles { get; set; }
    /// <summary>Maximum cells materialized during conversion.</summary>
    [Parameter] [ValidateRange(1, long.MaxValue)] public long? MaxCells { get; set; }
    /// <summary>Maximum spreadsheet rows.</summary>
    [Parameter] [ValidateRange(1, 1048576)] public int? MaxRows { get; set; }
    /// <summary>Maximum spreadsheet columns.</summary>
    [Parameter] [ValidateRange(1, 16384)] public int? MaxColumns { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new ExcelOpenDocumentConversionOptions();
        if (LossPolicy.HasValue) options.LossPolicy = LossPolicy.Value;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(IncludeBasicStyles))) options.IncludeBasicStyles = IncludeBasicStyles.IsPresent;
        if (MaxCells.HasValue) options.MaxCells = MaxCells.Value;
        if (MaxRows.HasValue) options.MaxRows = MaxRows.Value;
        if (MaxColumns.HasValue) options.MaxColumns = MaxColumns.Value;
        WriteObject(options);
    }
}
