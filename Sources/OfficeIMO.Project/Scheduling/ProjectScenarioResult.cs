namespace OfficeIMO.Project;

/// <summary>Calculated impact of an isolated change to one project revision.</summary>
public sealed class ProjectScenarioResult {
    internal ProjectScenarioResult(long revision, ProjectScheduleResult before, ProjectScheduleResult after,
        IReadOnlyList<ProjectChange> edits, CancellationToken token) {
        ModelRevision = revision;
        Edits = edits;
        Before = new ProjectScheduleSnapshot(before);
        After = new ProjectScheduleSnapshot(after);
        var remaining = after.Tasks.ToDictionary(t => t.TaskUid);
        var changes = new List<ProjectTaskImpact>();
        foreach (var task in before.Tasks) {
            token.ThrowIfCancellationRequested();
            if (!remaining.TryGetValue(task.TaskUid, out var next)) {
                changes.Add(new ProjectTaskImpact(task, null));
                continue;
            }
            remaining.Remove(task.TaskUid);
            if (task.Start != next.Start || task.Finish != next.Finish || task.IsCritical != next.IsCritical ||
                task.EarlyStart != next.EarlyStart || task.EarlyFinish != next.EarlyFinish ||
                task.LateStart != next.LateStart || task.LateFinish != next.LateFinish ||
                task.TotalSlackMinutes != next.TotalSlackMinutes || task.FreeSlackMinutes != next.FreeSlackMinutes ||
                task.IsSummary != next.IsSummary || !task.Duration.Equals(next.Duration) ||
                task.Calculation?.ActualCost != next.Calculation?.ActualCost ||
                task.Calculation?.ActualWork.Minutes != next.Calculation?.ActualWork.Minutes ||
                !Equals(task.Calculation?.ActualDuration, next.Calculation?.ActualDuration) ||
                task.Calculation?.PercentComplete != next.Calculation?.PercentComplete ||
                task.Calculation?.PhysicalPercentComplete != next.Calculation?.PhysicalPercentComplete ||
                task.Calculation?.Cost != next.Calculation?.Cost || task.Calculation?.Work.Minutes != next.Calculation?.Work.Minutes)
                changes.Add(new ProjectTaskImpact(task, next));
        }
        foreach (var task in after.Tasks) {
            token.ThrowIfCancellationRequested();
            if (remaining.ContainsKey(task.TaskUid)) changes.Add(new ProjectTaskImpact(null, task));
        }
        Changes = changes.AsReadOnly();
    }

    /// <summary>Source revision when the scenario began.</summary>
    public long ModelRevision { get; }
    /// <summary>Schedule calculated before the edit.</summary>
    public ProjectScheduleSnapshot Before { get; }
    /// <summary>Schedule calculated after the edit.</summary>
    public ProjectScheduleSnapshot After { get; }
    /// <summary>Changed dates, duration, summary status, slack, criticality, progress, work or cost in original outline order, followed by additions.</summary>
    public IReadOnlyList<ProjectTaskImpact> Changes { get; }
    /// <summary>Typed model changes made by the callback, including edits that did not affect the schedule.</summary>
    public IReadOnlyList<ProjectChange> Edits { get; }
}

/// <summary>One task matched by stable UID within a scenario.</summary>
public sealed class ProjectTaskImpact {
    internal ProjectTaskImpact(ProjectTaskSchedule? before, ProjectTaskSchedule? after) {
        Before = before;
        After = after;
    }
    /// <summary>Task identity shared by both schedules.</summary>
    public int TaskUid => (Before ?? After!).TaskUid;
    /// <summary>Original result, absent for an addition.</summary>
    public ProjectTaskSchedule? Before { get; }
    /// <summary>Proposed result, absent for a removal.</summary>
    public ProjectTaskSchedule? After { get; }
    /// <summary>Proposed minus original cost. Absent when either cost is unknown.</summary>
    public decimal? CostChange => After?.Calculation?.Cost - Before?.Calculation?.Cost;
    /// <summary>Elapsed change in finish time, absent for an addition or removal.</summary>
    public TimeSpan? FinishChange => After?.Finish - Before?.Finish;
}
