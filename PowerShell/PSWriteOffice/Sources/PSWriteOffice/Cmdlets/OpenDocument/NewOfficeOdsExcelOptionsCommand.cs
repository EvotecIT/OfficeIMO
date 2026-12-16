using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Excel.OpenDocument;

namespace PSWriteOffice.Cmdlets.OpenDocument;

/// <summary>Creates ODS to Excel conversion settings.</summary>
/// <example>
///   <summary>Convert a bounded worksheet area with basic styles.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeOdsExcelOptions -IncludeBasicStyles -MaxRows 10000 -MaxColumns 100
/// Convert-OfficeDocument -Path .\Data.ods -OutputPath .\Data.xlsx -Options $options</code>
/// </example>
/// <example>
///   <summary>Bound a large spreadsheet import.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeOdsExcelOptions -MaxRows 200000 -MaxColumns 200
/// Convert-OfficeDocument -Path .\Archive\Ledger.ods -OutputPath .\Finance\Ledger.xlsx -Options $options</code>
///   <para>Limits the rows and columns read from each ODS file.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeOdsExcelOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(OdsExcelExportOptions))]
public sealed class NewOfficeOdsExcelOptionsCommand : PSCmdlet {
    /// <summary>Fail the conversion when the target cannot carry all of the source. Without it the loss is reported.</summary>
    [Parameter] public SwitchParameter FailOnLoss { get; set; }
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
        var options = new OdsExcelExportOptions();
        if (FailOnLoss.IsPresent) options.LossPolicy = OfficeLossPolicy.Fail;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(IncludeBasicStyles))) options.IncludeBasicStyles = IncludeBasicStyles.IsPresent;
        if (MaxCells.HasValue) options.MaxCells = MaxCells.Value;
        if (MaxRows.HasValue) options.MaxRows = MaxRows.Value;
        if (MaxColumns.HasValue) options.MaxColumns = MaxColumns.Value;
        WriteObject(options);
    }
}
