using System.Management.Automation;
using OfficeIMO.Project;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Shows how an edit would move the schedule without changing the project.</summary>
/// <para>The script block edits a copy of the project, passed as its first argument. The result holds the schedule before and after, and each task that moves.</para>
/// <example>
///   <summary>See what moves when a two-day wait is added to a link.</summary>
///   <code>$impact = $project | Test-OfficeProjectScenario { param($plan) $plan.Dependencies[0].Lag = [OfficeIMO.Project.ProjectDuration]::WorkingDays(2) }
/// $impact.Changes | Format-Table TaskUid, FinishChange, CostChange</code>
/// </example>
/// <example>
///   <summary>Compare several delays.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>foreach ($days in 1, 3, 5) {
///     $impact = Test-OfficeProjectScenario -Document $project -DatesOnly { param($copy) $copy.Dependencies[0].Lag = [OfficeIMO.Project.ProjectDuration]::WorkingDays($days) }
///     [pscustomobject]@{ LagDays = $days; Finish = ($impact.After.Tasks | Measure-Object Finish -Maximum).Maximum }
/// }</code>
///   <para>Reports the project finish for a lag of one, three and five days.</para>
/// </example>
[Cmdlet(VerbsDiagnostic.Test, "OfficeProjectScenario", DefaultParameterSetName = "Document")]
[OutputType(typeof(ProjectScenarioResult))]
public sealed class TestOfficeProjectScenarioCommand : PSCmdlet {
    /// <summary>Project to examine.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public ProjectDocument Document { get; set; } = null!;

    /// <summary>Edit to try. It receives the copy as its first argument.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    [ValidateNotNull]
    public ScriptBlock ScriptBlock { get; set; } = null!;

    /// <summary>Calculate task dates only, without assignments and costs.</summary>
    [Parameter]
    public SwitchParameter DatesOnly { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        Document ??= OfficeDocumentContext.Find<ProjectDocument>() ?? throw new PSInvalidOperationException("Provide -Document or use a Project content block.");
        WriteObject(Document.PreviewScenario(plan => ScriptBlock.Invoke(plan), new ProjectScheduleOptions { CalculateAssignments = !DatesOnly.IsPresent }));
    }
}
