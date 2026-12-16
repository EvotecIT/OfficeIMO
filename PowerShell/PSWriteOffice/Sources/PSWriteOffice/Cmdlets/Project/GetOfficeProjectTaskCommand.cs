using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Project;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Returns project tasks as pipeline objects.</summary>
/// <example>
///   <summary>Returns project tasks as pipeline objects.</summary>
///   <code>$project | Get-OfficeProjectTask | Select-Object Uid, Name, Start, Finish</code>
/// </example>
/// <example>
///   <summary>Report unfinished tasks.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$project = Open-OfficeProject -Path .\Plans\Website.mpp -ReadOnly
/// Get-OfficeProjectTask -Document $project |
///     Where-Object { $_.PercentComplete -lt 100 } |
///     Select-Object Uid, Name, Start, Finish, PercentComplete |
///     Export-OfficeExcel -Path .\Reports\Open-Tasks.xlsx -Sheet 'Open tasks'
/// Close-OfficeProject -Document $project</code>
///   <para>Exports tasks that are not complete to a workbook for the weekly status meeting.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeProjectTask", DefaultParameterSetName = "Document")]
[OutputType(typeof(ProjectTask))]
public sealed class GetOfficeProjectTaskCommand : PSCmdlet {
    /// <summary>Project to inspect or change.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public ProjectDocument Document { get; set; } = null!;

    /// <summary>Optional stable task UIDs.</summary>
    [Parameter]
    public int[]? Uid { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        Document ??= OfficeDocumentContext.Find<ProjectDocument>() ?? throw new PSInvalidOperationException("Provide -Document or use a Project content block.");
        var tasks = Document.AllTasks;
        if (Uid != null) tasks = tasks.Where(task => Uid.Contains(task.Uid));
        WriteObject(tasks, enumerateCollection: true);
    }
}
