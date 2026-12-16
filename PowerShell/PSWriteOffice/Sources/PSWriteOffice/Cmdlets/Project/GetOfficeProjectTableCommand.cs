using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Project;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Returns a project's tasks, resources, assignments and calendars as tables.</summary>
/// <para>Use -Kind to get one table as objects. Without it the command returns all four tables, ready for Import-OfficeProjectTable. Tables hold only basic columns. A warning names each kind of data they leave out, such as dependencies or baselines; the result's Report property has the details.</para>
/// <example>
///   <summary>Write the task table to a CSV file.</summary>
///   <code>$project | Get-OfficeProjectTable -Kind Tasks | Export-Csv ./tasks.csv</code>
/// </example>
/// <example>
///   <summary>See what the tables leave out.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$project = Open-OfficeProject -Path .\Plans\Website.mpp -ReadOnly
/// $export = Get-OfficeProjectTable -Document $project
/// $export.Report.Diagnostics | Select-Object Code, Message
/// Close-OfficeProject -Document $project</code>
///   <para>Gets all four tables and shows the report.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeProjectTable", DefaultParameterSetName = "Document")]
[OutputType(typeof(ProjectDataExportResult), typeof(PSObject))]
public sealed class GetOfficeProjectTableCommand : PSCmdlet {
    /// <summary>Project document.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public ProjectDocument Document { get; set; } = null!;
    /// <summary>Return this table's rows as objects, with one property per column.</summary>
    [Parameter(Position = 0)]
    public ProjectDataKind? Kind { get; set; }
    /// <summary>Maximum total rows.</summary>
    [Parameter]
    [ValidateRange(1, int.MaxValue)]
    public int MaxRows { get; set; } = 100000;
    /// <summary>Maximum total cells.</summary>
    [Parameter]
    [ValidateRange(1, int.MaxValue)]
    public int MaxCells { get; set; } = 2000000;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        Document ??= OfficeDocumentContext.Find<ProjectDocument>() ?? throw new PSInvalidOperationException("Provide -Document or use a Project content block.");
        var result = Document.ExportTables(MaxRows, MaxCells);
        foreach (var finding in result.Report.Diagnostics) {
            if (finding.Severity == OfficeDiagnosticSeverity.Information) WriteVerbose(finding.Message);
            else WriteWarning(finding.Message);
        }
        if (!Kind.HasValue) {
            WriteObject(result);
            return;
        }
        var table = result.Tables.First(item => item.Kind == Kind.Value).Table;
        foreach (var row in table.Rows) {
            var item = new PSObject();
            for (int column = 0; column < table.Headers.Count; column++) item.Properties.Add(new PSNoteProperty(table.Headers[column], row[column]));
            WriteObject(item);
        }
    }
}
