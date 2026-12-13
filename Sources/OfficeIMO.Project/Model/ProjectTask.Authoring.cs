namespace OfficeIMO.Project;

public sealed partial class ProjectTask {
    /// <summary>Sets stored start and finish dates without scheduling.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetDates(DateTime start, DateTime finish) { Start = start; Finish = finish; }
    /// <summary>Marks a zero-duration milestone, or sets the stored milestone flag when the value is not true.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetMilestone(bool? value) {
        IsMilestone = value;
        if (value == true) Duration = ProjectDuration.WorkingMinutes(0);
    }
}
