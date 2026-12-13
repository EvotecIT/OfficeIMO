using System.Collections;
using System.Collections.Generic;
using System.Management.Automation;
using PSWriteOffice.Foundation;
using OfficeIMO;
using OfficeIMO.Project;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Explicitly calculates a schedule and optionally applies its dates.</summary>
/// <example>
///   <summary>Explicitly calculates a schedule and optionally applies its dates.</summary>
///   <code>$project | Invoke-OfficeProjectSchedule -CalculateAssignments -Apply</code>
/// </example>
/// <example>
///   <summary>Change a scheduled task to seven working days and move everything that depends on it.</summary>
///   <code>$project | Invoke-OfficeProjectSchedule -TaskDuration @{ 2 = 7 } -Apply</code>
/// </example>
[Cmdlet(VerbsLifecycle.Invoke, "OfficeProjectSchedule", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(ProjectScheduleResult))]
public sealed class InvokeOfficeProjectScheduleCommand : PSCmdlet {
    /// <summary>Project to inspect or change.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public ProjectDocument Document { get; set; } = null!;

    /// <summary>Also calculate assignment work and costs.</summary>
    [Parameter]
    public SwitchParameter CalculateAssignments { get; set; }

    /// <summary>New durations by task UID, as working days or ProjectDuration values. Remaining work and cost follow, recorded progress stays. Includes assignment calculation.</summary>
    [Parameter]
    public Hashtable? TaskDuration { get; set; }

    /// <summary>Apply an error-free result to this project. Otherwise return a calculation without changing stored dates.</summary>
    [Parameter]
    public SwitchParameter Apply { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        Document ??= OfficeDocumentContext.Find<ProjectDocument>() ?? throw new PSInvalidOperationException("Provide -Document or use a Project content block.");
        if (Apply.IsPresent && !ShouldProcess(Document.Name ?? "Project", "Apply calculated schedule")) return;
        var options = new ProjectScheduleOptions { CalculateAssignments = CalculateAssignments.IsPresent };
        if (TaskDuration != null) {
            var durations = new Dictionary<int, ProjectDuration>();
            foreach (DictionaryEntry item in TaskDuration) {
                object? value = item.Value is PSObject wrapped ? wrapped.BaseObject : item.Value;
                durations[LanguagePrimitives.ConvertTo<int>(item.Key)] = value as ProjectDuration? ?? ProjectDuration.WorkingDays(LanguagePrimitives.ConvertTo<decimal>(value));
            }
            options.TaskDurationOverrides = durations;
            options.CalculateAssignments = true;
        }
        WriteObject(Apply.IsPresent ? Document.Recalculate(options) : Document.CalculateSchedule(options));
    }
}
