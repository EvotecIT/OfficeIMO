using System.Management.Automation;
using OfficeIMO.Project;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Stores the current schedule as a baseline, so later progress can be compared with it.</summary>
/// <example>
///   <summary>Schedule the project and store baseline 0.</summary>
///   <code>$project | Invoke-OfficeProjectSchedule -CalculateAssignments -Apply | Out-Null
/// $project | Set-OfficeProjectBaseline</code>
/// </example>
/// <example>
///   <summary>Store a second baseline after a replan.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$project = Open-OfficeProject -Path .\Plans\Website.mpp
/// Invoke-OfficeProjectSchedule -Document $project -CalculateAssignments -Apply | Out-Null
/// Set-OfficeProjectBaseline -Document $project -Number 1 -Force
/// Save-OfficeProject -Document $project
/// Close-OfficeProject -Document $project</code>
///   <para>Recalculates the plan, stores baseline 1 and saves the file.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeProjectBaseline", DefaultParameterSetName = "Document")]
[OutputType(typeof(ProjectDocument))]
public sealed class SetOfficeProjectBaselineCommand : PSCmdlet {
    /// <summary>Project to change.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public ProjectDocument Document { get; set; } = null!;

    /// <summary>Baseline number, 0 to 10.</summary>
    [Parameter(Position = 0)]
    [ValidateRange(0, 10)]
    public int Number { get; set; }

    /// <summary>Schedule to store. It must include assignments and match the project's current state. Omit it to calculate one.</summary>
    [Parameter]
    public ProjectScheduleResult? Schedule { get; set; }

    /// <summary>Replace the baseline when that number is already in use.</summary>
    [Parameter]
    public SwitchParameter Force { get; set; }

    /// <summary>Return the project.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        Document ??= OfficeDocumentContext.Find<ProjectDocument>() ?? throw new PSInvalidOperationException("Provide -Document or use a Project content block.");
        var schedule = Schedule ?? Document.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
        Document.CaptureBaseline(schedule, Number, Force.IsPresent);
        if (PassThru.IsPresent) WriteObject(Document);
    }
}
