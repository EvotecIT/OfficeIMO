using PSWriteOffice.Services.Project;
using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Project;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Adds a task or summary with a duration expressed in working days.</summary>
/// <example>
///   <summary>Adds a task or summary with a duration expressed in working days.</summary>
///   <code>$project | Add-OfficeProjectTask -Name Design -DurationDays 3 -PassThru</code>
/// </example>
/// <example>
///   <summary>Build phases with summary tasks.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$phases = [ordered]@{
///     Discovery = @{ 'Stakeholder interviews' = 4; 'Requirements sign-off' = 1 }
///     Delivery = @{ 'Build' = 15; 'User acceptance testing' = 5 }
/// }
/// New-OfficeProject -Path .\Plans\Website.mpp -Name 'Website redesign' -StartDate '2026-11-09' {
///     foreach ($phase in $phases.Keys) {
///         $summary = Add-OfficeProjectTask $phase -Summary -PassThru
///         foreach ($task in $phases[$phase].GetEnumerator()) {
///             Add-OfficeProjectTask $task.Key -DurationDays $task.Value -Parent $summary
///         }
///     }
///     Add-OfficeProjectTask 'Go live' -DurationDays 0
/// }</code>
///   <para>Adds a summary task per phase with child tasks and a milestone at the end.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeProjectTask", DefaultParameterSetName = "Document")]
[OutputType(typeof(ProjectTask))]
[Alias("ProjectTask") ]
public sealed class AddOfficeProjectTaskCommand : PSCmdlet {
    /// <summary>Project to inspect or change.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public ProjectDocument Document { get; set; } = null!;

    /// <summary>Task name.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Name { get; set; } = string.Empty;

    /// <summary>Working duration in days.</summary>
    [Parameter]
    [ValidateRange(0d, 1000000d)]
    public decimal? DurationDays { get; set; }

    /// <summary>Parent summary UID; omission adds a root task.</summary>
    [Parameter]
    [OfficeProjectTaskTransformation]
    public OfficeProjectTaskSelector? Parent { get; set; }

    /// <summary>Create a summary task.</summary>
    [Parameter]
    public SwitchParameter Summary { get; set; }

    /// <summary>Use manual task scheduling instead of automatic scheduling.</summary>
    [Parameter]
    public SwitchParameter Manual { get; set; }

    /// <summary>Return the created or changed object.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        Document ??= OfficeDocumentContext.Find<ProjectDocument>() ?? throw new PSInvalidOperationException("Provide -Document or use a Project content block.");
        var collection = Parent != null ? Parent.Resolve(Document).Children : Document.Tasks;
        var task = Summary.IsPresent ? collection.AddSummary(Name) : collection.Add(Name);
        task.IsManual = Manual.IsPresent;
        task.IsActive = true;
        task.IsNull = false;
        task.IsMilestone = DurationDays == 0;
        task.IsCritical = false;
        task.EffortDriven = false;
        if (DurationDays.HasValue) task.Duration = ProjectDuration.WorkingDays(DurationDays.Value);
        Document.NormalizeDisplayIds(overwriteExplicit: false);
        if (PassThru.IsPresent) WriteObject(task);
    }
}
