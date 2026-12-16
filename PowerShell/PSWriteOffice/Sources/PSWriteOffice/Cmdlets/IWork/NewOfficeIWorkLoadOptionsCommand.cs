using System.Management.Automation;
using OfficeIMO.IWork;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.IWork;

/// <summary>Creates native IWorkLoadOptions settings for document operations.</summary>
/// <example><summary>Create default settings.</summary><code>$options = New-OfficeIWorkLoadOptions</code></example>
/// <example>
///   <summary>Open untrusted Keynote files lean.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeIWorkLoadOptions -NoSourceRecords -MaxInputBytes 52428800 -MaxProjectedImageBytes 20971520
/// Get-ChildItem -Path .\Inbox -Filter *.key | ForEach-Object { Open-OfficeIWork -LiteralPath $_.FullName -LoadOptions $options }</code>
///   <para>Lower the package limits and drop source records for files from email.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeIWorkLoadOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(OfficeIMO.IWork.IWorkLoadOptions))]
public sealed class NewOfficeIWorkLoadOptionsCommand : OfficeCmdlet {
    /// <summary>NoSourceRecords override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public SwitchParameter NoSourceRecords { get; set; }
    /// <summary>Largest input file, in bytes; omission keeps the engine default.</summary>
    [Parameter(ParameterSetName = "Default")] public long? MaxInputBytes { get; set; }
    /// <summary>MaxEntryCount override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxEntryCount { get; set; }
    /// <summary>MaxEntryBytes override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public long? MaxEntryBytes { get; set; }
    /// <summary>MaxTotalEntryBytes override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public long? MaxTotalEntryBytes { get; set; }
    /// <summary>MaxTableRows override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxTableRows { get; set; }
    /// <summary>MaxTableColumns override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxTableColumns { get; set; }
    /// <summary>MaxMaterializedCells override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public int? MaxMaterializedCells { get; set; }
    /// <summary>MaxProjectedImageBytes override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public long? MaxProjectedImageBytes { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new OfficeIMO.IWork.IWorkLoadOptions();
        if (BoundSwitch(nameof(NoSourceRecords)) is bool valueNoSourceRecords) options.PreserveSourceRecords = !valueNoSourceRecords;
        if (MaxInputBytes != null) options.MaxInputBytes = MaxInputBytes.Value;
        if (MaxEntryCount != null) options.MaxEntryCount = MaxEntryCount.Value;
        if (MaxEntryBytes != null) options.MaxEntryBytes = MaxEntryBytes.Value;
        if (MaxTotalEntryBytes != null) options.MaxTotalEntryBytes = MaxTotalEntryBytes.Value;
        if (MaxTableRows != null) options.MaxTableRows = MaxTableRows.Value;
        if (MaxTableColumns != null) options.MaxTableColumns = MaxTableColumns.Value;
        if (MaxMaterializedCells != null) options.MaxMaterializedCells = MaxMaterializedCells.Value;
        if (MaxProjectedImageBytes != null) options.MaxProjectedImageBytes = MaxProjectedImageBytes.Value;
        WriteObject(options);
    }
}
