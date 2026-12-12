namespace OfficeIMO.Project;

internal sealed partial class ProjectScheduler {
    private bool UsesLateDates(Node node) =>
        _document.Settings.ScheduleFromStart == false && node.Task.ConstraintType != ProjectConstraintType.AsSoonAsPossible ||
        node.Task.ConstraintType == ProjectConstraintType.AsLateAsPossible;

    private List<ProjectScheduleDecision>? Trace(Node node, bool late) =>
        _options.ExplainDates && UsesLateDates(node) == late ? node.Decisions ??= new List<ProjectScheduleDecision>() : null;

    private static IReadOnlyList<ProjectScheduleDecision>? FinalDecisions(Node node) {
        if (node.Decisions == null) return null;
        if (node.Plan != null) {
            foreach (var assignment in node.Plan.Assignments)
                node.Decisions.Add(new ProjectScheduleDecision(ProjectScheduleRule.Assignment, assignment.Start,
                    assignment.Finish, assignment: assignment.AssignmentUid));
        }
        node.Decisions.Add(new ProjectScheduleDecision(ProjectScheduleRule.Task, node.Start, node.Finish));
        return node.Decisions.AsReadOnly();
    }

    private IReadOnlyList<ProjectScheduleDecision>? SummaryDecisions(ProjectTaskSchedule[] children) {
        if (!_options.ExplainDates) return null;
        var start = children.Min(child => child.Start);
        var finish = children.Max(child => child.Finish);
        var decisions = new List<ProjectScheduleDecision>();
        foreach (var child in children) {
            if (child.Start == start || child.Finish == finish)
                decisions.Add(new ProjectScheduleDecision(ProjectScheduleRule.Child, child.Start == start ? start : null,
                    child.Finish == finish ? finish : null, child.TaskUid));
        }
        return decisions.AsReadOnly();
    }
}
