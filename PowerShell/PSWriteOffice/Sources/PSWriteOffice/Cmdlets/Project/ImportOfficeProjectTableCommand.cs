using System.Management.Automation;
using OfficeIMO.Project;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Imports explicitly mapped tables into a new project without changing existing documents.</summary>
/// <example>
///   <summary>Imports explicitly mapped tables into a new project without changing existing documents.</summary>
///   <code>$taskTable | Import-OfficeProjectTable -Name Delivery -ReportVariable importReport</code>
/// </example>
/// <example>
///   <summary>Create a plan from tracker exports.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$tasks = Import-OfficeCsv -Path .\Data\Tracker-Tasks.csv |
///     ConvertTo-OfficeProjectTable -Kind Tasks -ColumnMap @{ Uid = 'Id'; Name = 'Title' }
/// $resources = Import-OfficeCsv -Path .\Data\Tracker-People.csv |
///     ConvertTo-OfficeProjectTable -Kind Resources -ColumnMap @{ Uid = 'Id'; Name = 'FullName' }
/// $project = Import-OfficeProjectTable -Table $tasks, $resources -Name 'Tracker import' -StartDate '2026-11-02' -ReportVariable importReport
/// $importReport
/// Save-OfficeProject -Document $project -Path .\Plans\Tracker-Import.mpp</code>
///   <para>Builds a project from mapped tasks and resources and saves it as .mpp.</para>
/// </example>
[Cmdlet(VerbsData.Import, "OfficeProjectTable", DefaultParameterSetName = "Table")]
[OutputType(typeof(ProjectDocument))]
public sealed class ImportOfficeProjectTableCommand : PSCmdlet {
    /// <summary>At most one table for each entity kind.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Table")]
    public ProjectMappedTable[] Table { get; set; } = Array.Empty<ProjectMappedTable>();
    /// <summary>Project name.</summary>
    [Parameter]
    public string? Name { get; set; }
    /// <summary>Explicit local start date.</summary>
    [Parameter]
    public DateTime? StartDate { get; set; }
    /// <summary>Imported project calendar UID.</summary>
    [Parameter]
    public int? CalendarUid { get; set; }
    /// <summary>Allow source columns that are not mapped. Each ignored column is reported.</summary>
    [Parameter]
    public SwitchParameter AllowUnmappedColumns { get; set; }
    /// <summary>Maximum rows across all tables.</summary>
    [Parameter]
    [ValidateRange(1, int.MaxValue)]
    public int MaxRows { get; set; } = 100000;
    /// <summary>Variable that receives the import result, including its report.</summary>
    [Parameter]
    public string? ReportVariable { get; set; }

    private readonly List<ProjectMappedTable> _tables = new();
    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (_tables.Count + Table.Length > 4) throw new PSArgumentException("Supply at most four mapped tables.");
        _tables.AddRange(Table);
    }
    /// <inheritdoc />
    protected override void EndProcessing() {
        var result = ProjectDocument.ImportTables(_tables, new ProjectDataImportOptions {
            Name = Name, Start = StartDate, CalendarUid = CalendarUid,
            AllowUnmappedColumns = AllowUnmappedColumns.IsPresent, MaxRows = MaxRows
        });
        if (!string.IsNullOrWhiteSpace(ReportVariable)) SessionState.PSVariable.Set(ReportVariable, result);
        foreach (var finding in result.Report.Diagnostics) WriteWarning(finding.Message);
        WriteObject(result.Document);
    }
}
