using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO.Project;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Captures a Gantt chart, timeline, network, usage view or table of a project for Export-OfficeProjectReport.</summary>
/// <para>The view uses calculated dates unless you add -StoredDates. The project itself does not change.</para>
/// <example>
///   <summary>Save a Gantt chart of a plan.</summary>
///   <code>$project | Get-OfficeProjectView -Kind Gantt | Export-OfficeProjectReport -Path ./delivery.pdf</code>
/// </example>
/// <example>
///   <summary>Show an MPP file with the dates Microsoft Project saved in it.</summary>
///   <code>Open-OfficeProject ./delivery.mpp -ReadOnly | Get-OfficeProjectView -StoredDates | Export-OfficeProjectReport -Path ./delivery.pdf</code>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeProjectView", DefaultParameterSetName = "Document")]
[OutputType(typeof(ProjectView))]
public sealed class GetOfficeProjectViewCommand : PSCmdlet {
    /// <summary>Project document.</summary>
    [Parameter(ValueFromPipeline = true)]
    public ProjectDocument Document { get; set; } = null!;
    /// <summary>Schedule to show, from Invoke-OfficeProjectSchedule. Omit it to calculate one for this view.</summary>
    [Parameter]
    public ProjectScheduleResult? Schedule { get; set; }
    /// <summary>Show the dates stored in the project instead of calculating them. Usage views and histograms need a calculated schedule.</summary>
    [Parameter]
    public SwitchParameter StoredDates { get; set; }
    /// <summary>Layout of the view.</summary>
    [Parameter(ParameterSetName = "Document")]
    public ProjectViewKind Kind { get; set; } = ProjectViewKind.Gantt;
    /// <summary>Selection, timescale and page settings from New-OfficeProjectViewOptions.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Options")]
    public ProjectViewOptions? Options { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        Document ??= OfficeDocumentContext.Find<ProjectDocument>() ?? throw new PSInvalidOperationException("Provide -Document or use a Project content block.");
        if (StoredDates.IsPresent && Schedule != null) throw new PSArgumentException("Use either -Schedule or -StoredDates.", nameof(StoredDates));
        var schedule = StoredDates.IsPresent ? null : Schedule ?? Document.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
        WriteObject(Document.CreateView(Options ?? new ProjectViewOptions { Kind = Kind }, schedule));
    }
}
