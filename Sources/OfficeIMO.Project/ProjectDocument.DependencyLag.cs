namespace OfficeIMO.Project;

public sealed partial class ProjectDocument {
    internal ProjectNativeLagUpdate? QualifiedNativeLagUpdate { get; private set; }

    /// <summary>Previews a working lag edit on the local finish-to-start link to an automatic terminal milestone in a qualified MPP14 project.</summary>
    /// <remarks>Both schedules are calculated without changing the source document. Lag increases use whole project workdays in the stored working duration format.</remarks>
    public ProjectDependencyLagImpactResult PreviewDependencyLag(ProjectDependency dependency, ProjectDuration proposedLag,
        CancellationToken cancellationToken = default) {
        EnsureNotDisposed();
        ArgumentNullException.ThrowIfNull(dependency);
        cancellationToken.ThrowIfCancellationRequested();
        if (HasActiveUpdate || IsModified)
            throw new InvalidOperationException("Reopen the original MPP14 project before previewing a dependency lag.");
        if (NativeSource is not { WeeklyAssignmentProfileQualified: true } source || source.Info.IsTemplate || source.Info.HasSignatureStorage)
            throw new NotSupportedException("A lag preview requires an unsigned MPP14 project qualified for weekly assignment scheduling.");
        if (Dependencies.Count != 1 || Dependencies[0] != dependency || dependency.Predecessor == null ||
            dependency.Type != ProjectDependencyType.FinishToStart || dependency.CrossProject == true || dependency.CrossProjectName != null ||
            Settings.ScheduleFromStart != true || dependency.Lag is not ProjectDuration originalLag || originalLag.IsElapsed ||
            originalLag.IsEstimated || originalLag.Value < 0 || !IsWeeklyLagPlan(dependency.Predecessor, dependency.Successor))
            throw new NotSupportedException("A lag preview requires one top-level automatic fixed-units task linked to one top-level automatic unassigned milestone.");
        decimal originalMinutes = ProjectTimeUnits.Minutes(originalLag, Settings);
        decimal proposedMinutes = ProjectTimeUnits.Minutes(proposedLag, Settings);
        decimal minutesPerDay = ProjectTimeUnits.MinutesPerUnit(ProjectDurationUnit.Day, false, Settings);
        if (proposedLag.Unit != originalLag.Unit || proposedLag.IsElapsed || proposedLag.IsEstimated ||
            minutesPerDay <= 0 || proposedMinutes < originalMinutes || proposedMinutes > int.MaxValue / 10m ||
            (proposedMinutes - originalMinutes) % minutesPerDay != 0 ||
            proposedMinutes * 10 != decimal.Truncate(proposedMinutes * 10))
            throw new ArgumentOutOfRangeException(nameof(proposedLag),
                "Keep or increase the working lag by whole project workdays in its stored display unit.");

        var before = CalculateDependencyLagSchedule(dependency, cancellationToken);
        using var candidate = Clone(cancellationToken: cancellationToken);
        var candidateLink = candidate.Dependencies[0];
        candidateLink.Lag = proposedLag;
        var after = candidate.CalculateDependencyLagSchedule(candidateLink, cancellationToken);
        if (Revision != before.Schedule.ModelRevision || HasActiveUpdate || IsModified || NativeSource != source)
            throw new InvalidOperationException("The project changed during the lag preview.");
        return new ProjectDependencyLagImpactResult(this, source, dependency, originalLag, proposedLag,
            before.Schedule, after.Schedule, before.Restriction, after.Restriction);
    }

    private bool IsWeeklyLagPlan(ProjectTask predecessor, ProjectTask milestone) =>
        Tasks.Count == 3 && Tasks.Any(task => task.Uid == 0 && task.IsSummary && task.Children.Count == 0)
        && predecessor.Parent == null && !predecessor.IsSummary && predecessor.IsManual == false && predecessor.IsActive != false
        && predecessor.Type == ProjectTaskType.FixedUnits && milestone.Parent == null && IsWeeklyLagMilestone(milestone);

    private bool IsWeeklyLagMilestone(ProjectTask task) =>
        task.IsMilestone == true && !task.IsSummary && task.IsManual == false && task.IsActive != false && task.IsNull != true &&
        task.Duration?.Value == 0 && (task.ConstraintType is null or ProjectConstraintType.AsSoonAsPossible) &&
        !task.ConstraintDate.HasValue && !task.Deadline.HasValue && !task.ActualStart.HasValue && !task.ActualFinish.HasValue &&
        !(task.PercentComplete > 0) && !task.Stop.HasValue && !task.Resume.HasValue &&
        Assignments.Where(assignment => assignment.Task == task).All(ProjectNativeSchedulingProfile.IsWeeklyMilestonePlaceholder);

    private (ProjectScheduleResult Schedule, ProjectDependencyLagRestriction Restriction) CalculateDependencyLagSchedule(
        ProjectDependency dependency, CancellationToken token) {
        var scheduler = new ProjectScheduler(this, new ProjectScheduleOptions {
            CalculateAssignments = true,
            RequireQualifiedNativeInput = true
        }, token, explainedDependency: dependency);
        var schedule = scheduler.Calculate();
        schedule.Report.ThrowIfErrors();
        var milestone = schedule.Tasks.Single(task => task.TaskUid == dependency.Successor.Uid);
        if (scheduler.ExplainedRestriction is not ProjectDependencyLagRestriction restriction ||
            milestone.Start != restriction.EarliestSuccessorStart || milestone.Finish != milestone.Start)
            throw new NotSupportedException("The relationship does not determine the calculated milestone date.");
        return (schedule, restriction);
    }

    /// <summary>Applies a preview to its original document and revision, updating the verified milestone and project horizon caches.</summary>
    /// <remarks>Save explicitly to write the native file. Assignment work, baseline, and resource records are retained.</remarks>
    public void ApplyDependencyLag(ProjectDependencyLagImpactResult impact, CancellationToken cancellationToken = default) {
        EnsureMutable();
        ArgumentNullException.ThrowIfNull(impact);
        cancellationToken.ThrowIfCancellationRequested();
        if (impact.Document != this || impact.Source != NativeSource || impact.ModelRevision != Revision || HasActiveUpdate || IsModified)
            throw new InvalidOperationException("The lag preview belongs to another document, source, or stale revision.");
        if (impact.OriginalLag.Equals(impact.ProposedLag)) return;

        var before = impact.Before.Tasks;
        var after = impact.After.Tasks;
        var beforeMilestone = before.Single(task => task.TaskUid == impact.SuccessorTaskUid);
        var afterMilestone = after.Single(task => task.TaskUid == impact.SuccessorTaskUid);
        var beforeSummary = before.Single(task => task.TaskUid == 0);
        var afterSummary = after.Single(task => task.TaskUid == 0);
        var milestone = impact.Dependency.Successor;
        var summary = Tasks.GetByUid(0);
        var placeholder = Assignments.Single(assignment => assignment.Task == milestone);
        if (!ProjectNativeSchedulingProfile.IsWeeklyMilestonePlaceholder(placeholder) ||
            !MatchesStoredDates(milestone, beforeMilestone) || placeholder.Start != beforeMilestone.Start || placeholder.Finish != beforeMilestone.Finish ||
            Settings.FinishDate != beforeSummary.Finish || summary.Finish != beforeSummary.Finish ||
            summary.EarlyFinish != beforeSummary.EarlyFinish || summary.LateFinish != beforeSummary.LateFinish ||
            !summary.Duration.Equals(beforeSummary.Duration) || !summary.RemainingDuration.Equals(beforeSummary.Duration) ||
            !beforeMilestone.Duration.Equals(afterMilestone.Duration) ||
            !SameLagWorkAndOtherTaskDates(impact))
            throw new NotSupportedException("The lag preview falls outside the verified native milestone cache update.");

        var values = new Dictionary<string, object?> {
            ["/Dependency[0]/Lag"] = impact.ProposedLag,
            ["/Settings/FinishDate"] = afterSummary.Finish,
            ["/Task[UID=0]/Duration"] = afterSummary.Duration,
            ["/Task[UID=0]/RemainingDuration"] = afterSummary.Duration,
            ["/Task[UID=0]/Finish"] = afterSummary.Finish,
            ["/Task[UID=0]/EarlyFinish"] = afterSummary.EarlyFinish,
            ["/Task[UID=0]/LateFinish"] = afterSummary.LateFinish
        };
        string milestonePath = "/Task[UID=" + milestone.Uid + "]";
        values.Add(milestonePath + "/Start", afterMilestone.Start);
        values.Add(milestonePath + "/Finish", afterMilestone.Finish);
        values.Add(milestonePath + "/EarlyStart", afterMilestone.EarlyStart);
        values.Add(milestonePath + "/EarlyFinish", afterMilestone.EarlyFinish);
        values.Add(milestonePath + "/LateStart", afterMilestone.LateStart);
        values.Add(milestonePath + "/LateFinish", afterMilestone.LateFinish);
        string placeholderPath = "/Assignment[UID=" + placeholder.Uid + "]";
        values.Add(placeholderPath + "/Start", afterMilestone.Start);
        values.Add(placeholderPath + "/Finish", afterMilestone.Finish);
        foreach (var date in values.Values.OfType<DateTime>()) _ = ProjectNativeCreation.Date(date);

        cancellationToken.ThrowIfCancellationRequested();
        var update = new ProjectNativeLagUpdate(impact.Source, Revision + 1, impact.Dependency, values);
        using (BeginUpdate()) {
            impact.Dependency.Lag = impact.ProposedLag;
            Settings.FinishDate = afterSummary.Finish;
            summary.Duration = afterSummary.Duration;
            summary.RemainingDuration = afterSummary.Duration;
            summary.Finish = afterSummary.Finish;
            summary.EarlyFinish = afterSummary.EarlyFinish;
            summary.LateFinish = afterSummary.LateFinish;
            milestone.Start = afterMilestone.Start;
            milestone.Finish = afterMilestone.Finish;
            milestone.EarlyStart = afterMilestone.EarlyStart;
            milestone.EarlyFinish = afterMilestone.EarlyFinish;
            milestone.LateStart = afterMilestone.LateStart;
            milestone.LateFinish = afterMilestone.LateFinish;
            placeholder.Start = afterMilestone.Start;
            placeholder.Finish = afterMilestone.Finish;
        }
        IsScheduleStale = false;
        AreWorkCostTotalsStale = false;
        QualifiedNativeLagUpdate = update;
    }

    private static bool MatchesStoredDates(ProjectTask task, ProjectTaskSchedule schedule) =>
        task.Start == schedule.Start && task.Finish == schedule.Finish && task.EarlyStart == schedule.EarlyStart &&
        task.EarlyFinish == schedule.EarlyFinish && task.LateStart == schedule.LateStart && task.LateFinish == schedule.LateFinish;

    private static bool SameLagWorkAndOtherTaskDates(ProjectDependencyLagImpactResult impact) {
        if (!impact.Before.Tasks.Where(IsUnaffected).Select(DateCaches).SequenceEqual(impact.After.Tasks.Where(IsUnaffected).Select(DateCaches)) ||
            !impact.Before.Tasks.Select(TaskFloat).SequenceEqual(impact.After.Tasks.Select(TaskFloat)))
            return false;
        var before = impact.Before.Assignments.Single();
        var after = impact.After.Assignments.Single();
        return (before.AssignmentUid, before.Start, before.Finish, before.Work.Minutes, before.ActualWork.Minutes) ==
            (after.AssignmentUid, after.Start, after.Finish, after.Work.Minutes, after.ActualWork.Minutes) &&
            before.Intervals.Select(Interval).SequenceEqual(after.Intervals.Select(Interval));

        bool IsUnaffected(ProjectTaskSchedule task) => task.TaskUid != 0 && task.TaskUid != impact.SuccessorTaskUid;
        static (int, DateTime, DateTime, DateTime, DateTime, DateTime, DateTime, ProjectDuration) DateCaches(ProjectTaskSchedule task) =>
            (task.TaskUid, task.Start, task.Finish, task.EarlyStart, task.EarlyFinish, task.LateStart, task.LateFinish, task.Duration);
        static (int, decimal, decimal, bool) TaskFloat(ProjectTaskSchedule task) =>
            (task.TaskUid, task.TotalSlackMinutes, task.FreeSlackMinutes, task.IsCritical);
        static (DateTime, DateTime, decimal, decimal, bool) Interval(ProjectAssignmentInterval interval) =>
            (interval.Start, interval.Finish, interval.Work.Minutes, interval.OvertimeWork.Minutes, interval.IsActual);
    }
}
