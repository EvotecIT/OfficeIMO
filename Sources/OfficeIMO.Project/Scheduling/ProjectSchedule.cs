using System.Collections.ObjectModel;

namespace OfficeIMO.Project;

/// <summary>What a schedule calculation covers, and its limits.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ProjectScheduleOptions {
    /// <summary>Keep the date bounds selected during scheduling on each task result.</summary>
    public bool ExplainDates { get; set; }
    /// <summary>Calculate independent assignment intervals, work, progress and costs. False retains the date-only profile.</summary>
    public bool CalculateAssignments { get; set; }
    /// <summary>Report an error for MPP timing records that a date calculation cannot interpret, such as contours and splits.
    /// By default the calculation uses the decoded dates, durations and calendars and reports a warning.</summary>
    public bool RejectUnsupportedNativeTiming { get; set; }
    /// <summary>Redistribute an effort-driven task's remaining work across its current assignments, preserving completed work.</summary>
    public bool RedistributeEffortDrivenWork { get; set; }
    /// <summary>Move unfinished work that precedes the explicitly stored StatusDate to that boundary.</summary>
    public bool RescheduleRemainingAfterStatusDate { get; set; }
    /// <summary>Recompute actual costs from recorded actual work and rates. Otherwise stored actual costs are retained.</summary>
    public bool RecalculateActualCosts { get; set; }
    /// <summary>Maximum simultaneously materialized assignment and cost intervals, including temporary passes and resolved external projects, for one calculation.</summary>
    public int MaxIntervals { get; set; } = 1_000_000;
    /// <summary>Maximum calendar dates visited by an arithmetic operation; prevents infinite searches in closed calendars.</summary>
    public int MaxCalendarDays { get; set; } = 36600;
    /// <summary>Optional caller-controlled resolver for external Project XML predecessor references. The engine never opens external files itself.</summary>
    public ProjectExternalProjectResolver? ExternalProjectResolver { get; set; }
    /// <summary>Maximum distinct referring-project/reference pairs resolved during one calculation.</summary>
    public int MaxExternalProjects { get; set; } = 32;
    /// <summary>Maximum external dependency depth below the local project.</summary>
    public int MaxExternalDepth { get; set; } = 16;
    /// <summary>Maximum tasks retained across resolved external schedule proposals.</summary>
    public int MaxExternalTasks { get; set; } = 100000;
    /// <summary>Largest total slack, in working minutes, that still makes a task critical. Null uses the threshold stored in the project.</summary>
    public decimal? CriticalSlackMinutes { get; set; }

    /// <summary>Propose working durations by local task UID for automatic fixed-units tasks with flat assignments.
    /// Requires CalculateAssignments. Retains actuals and redistributes remaining work and materials only on the selected tasks.</summary>
    public IReadOnlyDictionary<int, ProjectDuration>? TaskDurationOverrides { get; set; }

    internal ProjectScheduleOptions Snapshot(bool includeDurations = true) {
        var copy = (ProjectScheduleOptions)MemberwiseClone();
        copy.TaskDurationOverrides = includeDurations ? TaskDurationOverrides?.ToDictionary(p => p.Key, p => p.Value) : null;
        return copy;
    }

    internal ProjectDuration? DurationFor(ProjectTask task) =>
        TaskDurationOverrides != null && TaskDurationOverrides.TryGetValue(task.Uid, out var value) ? value : task.Duration;
}

/// <summary>Calculated dates and float for one task. Values never mutate the stored task during calculation.</summary>
public sealed class ProjectTaskSchedule {
    internal ProjectTaskSchedule(int uid, DateTime start, DateTime finish, DateTime earlyStart, DateTime earlyFinish,
        DateTime lateStart, DateTime lateFinish, decimal total, decimal free, bool critical, bool summary, ProjectDuration duration, ProjectTaskWorkSchedule? calculation = null,
        DateTime beforeLevelingAnchor = default, DateTime forwardAnchor = default, IReadOnlyList<ProjectScheduleDecision>? decisions = null) {
        Decisions = decisions ?? Array.Empty<ProjectScheduleDecision>();
        TaskUid = uid; Start = start; Finish = finish; EarlyStart = earlyStart; EarlyFinish = earlyFinish;
        LateStart = lateStart; LateFinish = lateFinish; TotalSlackMinutes = total; FreeSlackMinutes = free; IsCritical = critical; IsSummary = summary;
        Duration = duration;
        Calculation = calculation;
        BeforeLevelingAnchor = beforeLevelingAnchor; ForwardAnchor = forwardAnchor;
    }
    internal ProjectTaskSchedule WithoutCalculation() => new ProjectTaskSchedule(TaskUid, Start, Finish, EarlyStart, EarlyFinish, LateStart, LateFinish,
        TotalSlackMinutes, FreeSlackMinutes, IsCritical, IsSummary, Duration, null, BeforeLevelingAnchor, ForwardAnchor, Decisions);
    // Keep the dependency/constraint bound distinct from actual start and assignment delays.
    internal DateTime BeforeLevelingAnchor { get; }
    internal DateTime ForwardAnchor { get; }
    /// <summary>Selected bounds and final intervals when ExplainDates was requested. Bound to the containing schedule revision.</summary>
    public IReadOnlyList<ProjectScheduleDecision> Decisions { get; }
    /// <summary>Stable task identity in the originating document.</summary>
    public int TaskUid { get; }
    /// <summary>Proposed start for the selected forward/backward policy.</summary>
    public DateTime Start { get; }
    /// <summary>Proposed finish.</summary>
    public DateTime Finish { get; }
    /// <summary>Calculated duration, including the resolved fixed-work equation or summary span.</summary>
    public ProjectDuration Duration { get; }
    /// <summary>Work, progress and cost totals when independent assignment calculation was requested.</summary>
    public ProjectTaskWorkSchedule? Calculation { get; }
    /// <summary>Earliest feasible start from the forward pass.</summary>
    public DateTime EarlyStart { get; }
    /// <summary>Earliest finish.</summary>
    public DateTime EarlyFinish { get; }
    /// <summary>Latest start respecting successors and the project finish/deadline bounds.</summary>
    public DateTime LateStart { get; }
    /// <summary>Latest finish.</summary>
    public DateTime LateFinish { get; }
    /// <summary>Signed working minutes between early and late start. Negative values expose an infeasible target.</summary>
    public decimal TotalSlackMinutes { get; }
    /// <summary>Working minutes this task can move without moving a successor's current bound.</summary>
    public decimal FreeSlackMinutes { get; }
    /// <summary>Whether total float meets the selected critical threshold.</summary>
    public bool IsCritical { get; }
    /// <summary>Whether this entry rolls up descendant dates.</summary>
    public bool IsSummary { get; }
}

/// <summary>Immutable schedule proposal bound to one document and mutation revision.</summary>
public sealed class ProjectScheduleResult {
    internal readonly ProjectDocument Document;
    internal readonly bool RecalculatedActualCosts;
    // Limits an applied result to the values a lag edit moves in a native plan.
    internal ProjectNativeLagUpdate? NativeLag { get; set; }
    internal ProjectScheduleResult(ProjectDocument document, long revision, IEnumerable<ProjectTaskSchedule> tasks, IEnumerable<OfficeDiagnostic> diagnostics,
        IEnumerable<ProjectAssignmentSchedule>? assignments = null, bool calculatedAssignments = false, IEnumerable<ProjectExternalScheduleSource>? externalSources = null, bool recalculatedActualCosts = false) {
        Document = document; ModelRevision = revision;
        RecalculatedActualCosts = recalculatedActualCosts;
        Tasks = new ReadOnlyCollection<ProjectTaskSchedule>(tasks.ToArray());
        Report = new ProjectReport(revision, diagnostics);
        Assignments = new ReadOnlyCollection<ProjectAssignmentSchedule>((assignments ?? Array.Empty<ProjectAssignmentSchedule>()).ToArray());
        CalculatedAssignments = calculatedAssignments;
        ExternalSources = new ReadOnlyCollection<ProjectExternalScheduleSource>((externalSources ?? Array.Empty<ProjectExternalScheduleSource>()).ToArray());
    }
    // The applied result shares the immutable calculation, including decisions and external revision guards.
    internal ProjectScheduleResult(ProjectScheduleResult applied, params OfficeDiagnostic[] additional) {
        Document = applied.Document;
        ModelRevision = Document.Revision;
        RecalculatedActualCosts = applied.RecalculatedActualCosts;
        Tasks = applied.Tasks;
        Assignments = applied.Assignments;
        CalculatedAssignments = applied.CalculatedAssignments;
        ExternalSources = applied.ExternalSources;
        NativeLag = applied.NativeLag;
        Report = new ProjectReport(ModelRevision, applied.Report.Diagnostics.Concat(additional));
    }

    /// <summary>External projects contributing predecessor bounds. The result's task and assignment collections remain local; resource-pool analysis is a separate operation.</summary>
    public IReadOnlyList<ProjectExternalScheduleSource> ExternalSources { get; }
    /// <summary>Model revision for this result. Recalculate returns the applied revision. Later changes invalidate it.</summary>
    public long ModelRevision { get; }
    /// <summary>Proposed task results, in outline order. Empty when input rules prevent calculation.</summary>
    public IReadOnlyList<ProjectTaskSchedule> Tasks { get; }
    /// <summary>Independent assignment dates, work and costs; empty for the date-only profile.</summary>
    public IReadOnlyList<ProjectAssignmentSchedule> Assignments { get; }
    /// <summary>Whether calculation used independent assignment and progress semantics.</summary>
    public bool CalculatedAssignments { get; }
    /// <summary>Structural errors, unsupported combinations, and constraint conflicts.</summary>
    public ProjectReport Report { get; }
}
