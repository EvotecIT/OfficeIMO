namespace OfficeIMO.Project;

/// <summary>Detached task and assignment results from a preview. Costs depend on the calculation profile.</summary>
public sealed class ProjectScheduleSnapshot {
    internal ProjectScheduleSnapshot(ProjectScheduleResult schedule) {
        Tasks = schedule.Tasks;
        Assignments = schedule.Assignments;
        Report = schedule.Report;
    }

    /// <summary>Calculated task dates, float, and work totals.</summary>
    public IReadOnlyList<ProjectTaskSchedule> Tasks { get; }
    /// <summary>Calculated work intervals on the resource calendar.</summary>
    public IReadOnlyList<ProjectAssignmentSchedule> Assignments { get; }
    /// <summary>Diagnostics for the preview calculation.</summary>
    public ProjectReport Report { get; }
}
