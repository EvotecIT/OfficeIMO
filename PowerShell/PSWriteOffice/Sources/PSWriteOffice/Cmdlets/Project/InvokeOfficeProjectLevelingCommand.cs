using System.Management.Automation;
using OfficeIMO.Project;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Delays tasks until no work resource is booked beyond its available units.</summary>
/// <para>Without -Apply the project stays unchanged and the result shows the planned moves.</para>
/// <example>
///   <summary>Preview the moves, then level the project.</summary>
///   <code>($project | Invoke-OfficeProjectLeveling).Moves
/// $project | Invoke-OfficeProjectLeveling -Apply</code>
/// </example>
/// <example>
///   <summary>Level a plan without moving its finish.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$project = Open-OfficeProject -Path .\Plans\Website.mpp
/// Invoke-OfficeProjectLeveling -Document $project -WithinAvailableSlack -Apply | Out-Null
/// Save-OfficeProject -Document $project
/// Close-OfficeProject -Document $project</code>
///   <para>Uses only the available slack, then saves the file.</para>
/// </example>
[Cmdlet(VerbsLifecycle.Invoke, "OfficeProjectLeveling", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(ProjectLevelingResult))]
public sealed class InvokeOfficeProjectLevelingCommand : PSCmdlet {
    /// <summary>Project to level.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public ProjectDocument Document { get; set; } = null!;

    /// <summary>Move tasks only within their slack, so the project finish stays the same.</summary>
    [Parameter]
    public SwitchParameter WithinAvailableSlack { get; set; }

    /// <summary>Allow remaining work to be split around a conflict.</summary>
    [Parameter]
    public SwitchParameter AllowSplitting { get; set; }

    /// <summary>Longest delay of one task, in days.</summary>
    [Parameter]
    [ValidateRange(1, int.MaxValue)]
    public int MaxDelayDays { get; set; } = 366;

    /// <summary>Apply the result when it has no errors.</summary>
    [Parameter]
    public SwitchParameter Apply { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        Document ??= OfficeDocumentContext.Find<ProjectDocument>() ?? throw new PSInvalidOperationException("Provide -Document or use a Project content block.");
        var result = Document.CalculateLeveling(new ProjectLevelingOptions {
            WithinAvailableSlack = WithinAvailableSlack.IsPresent, AllowSplitting = AllowSplitting.IsPresent, MaxDelayDays = MaxDelayDays
        });
        if (Apply.IsPresent) {
            if (!ShouldProcess(Document.Name ?? "Project", "Level resources")) return;
            Document.ApplyLeveling(result);
        }
        WriteObject(result);
    }
}
