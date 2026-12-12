namespace OfficeIMO.Project;

/// <summary>Health, capacity and baseline comparisons from a single assignment schedule.</summary>
public sealed class ProjectScheduleAnalysis {
    internal ProjectScheduleAnalysis(ProjectScheduleResult schedule, ProjectResourceAllocationResult capacity,
        int baselineNumber, CancellationToken token) {
        Capacity = capacity;
        BaselineNumber = baselineNumber;
        var critical = new List<ProjectTaskSchedule>();
        var missed = new List<ProjectTaskSchedule>();
        var variances = new List<ProjectBaselineVariance>();
        foreach (var row in schedule.Tasks) {
            token.ThrowIfCancellationRequested();
            var task = schedule.Document.Tasks.GetByUid(row.TaskUid);
            if (row.IsCritical) critical.Add(row);
            if (task.Deadline is DateTime deadline && row.Finish > deadline) missed.Add(row);
            var baseline = task.Baselines.SingleOrDefault(b => (b.Number ?? 0) == baselineNumber);
            if (baseline != null) variances.Add(new ProjectBaselineVariance(row, baseline));
        }
        CriticalTasks = critical.AsReadOnly();
        MissedDeadlines = missed.AsReadOnly();
        BaselineVariances = variances.AsReadOnly();
    }

    /// <summary>Critical tasks according to the threshold used by the supplied calculation.</summary>
    public IReadOnlyList<ProjectTaskSchedule> CriticalTasks { get; }
    /// <summary>Tasks whose calculated finish exceeds their deadline.</summary>
    public IReadOnlyList<ProjectTaskSchedule> MissedDeadlines { get; }
    /// <summary>Regular demand and overloads at this revision, including contributing assignment UIDs.</summary>
    public ProjectResourceAllocationResult Capacity { get; }
    /// <summary>Selected baseline slot from zero through ten.</summary>
    public int BaselineNumber { get; }
    /// <summary>Rows with a recorded baseline in the selected slot. Summary values already include children.</summary>
    public IReadOnlyList<ProjectBaselineVariance> BaselineVariances { get; }
}

/// <summary>Calculated values minus the selected baseline. Missing values stay unknown.</summary>
public sealed class ProjectBaselineVariance {
    internal ProjectBaselineVariance(ProjectTaskSchedule task, ProjectBaseline baseline) {
        TaskUid = task.TaskUid;
        StartChange = task.Start - baseline.Start;
        FinishChange = task.Finish - baseline.Finish;
        WorkChangeMinutes = task.Calculation?.Work.Minutes - baseline.Work?.Minutes;
        CostChange = task.Calculation?.Cost - baseline.Cost;
    }

    /// <summary>Stable task identity.</summary>
    public int TaskUid { get; }
    /// <summary>Wall-clock start shift, including nonworking time.</summary>
    public TimeSpan? StartChange { get; }
    /// <summary>Wall-clock finish shift, including nonworking time.</summary>
    public TimeSpan? FinishChange { get; }
    /// <summary>Additional work in minutes, negative for less work.</summary>
    public decimal? WorkChangeMinutes { get; }
    /// <summary>Additional cost in project currency, negative for savings.</summary>
    public decimal? CostChange { get; }
}
