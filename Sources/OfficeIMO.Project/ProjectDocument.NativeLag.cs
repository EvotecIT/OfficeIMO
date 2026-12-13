namespace OfficeIMO.Project;

// Microsoft Project stores split work that a date-only calculation cannot place. For one plan shape, a task followed by a
// milestone, the stored work can be scheduled and the few dates a longer lag moves are known, so the edit can be saved in place.
public sealed partial class ProjectDocument {
    private const string NativeLagPath = "/Dependency[0]/Lag";
    internal ProjectNativeLagUpdate? QualifiedNativeLagUpdate { get; private set; }

    /// <summary>Schedules a native plan from its stored work when the link's lag is the only edit. Returns null for every other plan.</summary>
    private ProjectScheduleResult? CalculateNativeLag(ProjectScheduleOptions options, CancellationToken token, out OfficeDiagnostic? limit) {
        limit = null;
        if (options.CalculateAssignments || NativeSource is not { WeeklyAssignmentProfileQualified: true } source ||
            source.Info.IsTemplate || source.Info.HasSignatureStorage || Dependencies.Count != 1 || !IsNativeLagPlan(Dependencies[0])) return null;
        var current = ProjectModelSnapshot.Capture(this, token, native: true);
        var pending = QualifiedNativeLagUpdate;
        if (pending != null && pending.Source != source) pending = null;
        foreach (string path in current.Keys.Union(source.Snapshot.Keys)) {
            current.TryGetValue(path, out var value); source.Snapshot.TryGetValue(path, out var stored);
            if (path == NativeLagPath || Equals(value, stored)) continue;
            // Values written by an earlier lag calculation may be replaced by the next one.
            if (pending == null || !pending.ExpectedValues.TryGetValue(path, out var applied) || !Equals(value, applied)) return null;
        }

        if (Dependencies[0].Lag is not ProjectDuration proposedLag) return null;
        using var plan = ReadBytes(source.Bytes, new ProjectLoadOptions { MaxInputBytes = Math.Max(new ProjectLoadOptions().MaxInputBytes, source.Bytes.Length) }, token);
        if (plan.NativeSource?.WeeklyAssignmentProfileQualified != true || plan.Dependencies.Count != 1 || !plan.IsNativeLagPlan(plan.Dependencies[0]) ||
            plan.Dependencies[0].Lag is not ProjectDuration storedLag) return null;
        decimal storedMinutes = ProjectTimeUnits.Minutes(storedLag, Settings), proposedMinutes = ProjectTimeUnits.Minutes(proposedLag, Settings);
        decimal minutesPerDay = ProjectTimeUnits.MinutesPerUnit(ProjectDurationUnit.Day, false, Settings);
        if (proposedLag.Unit != storedLag.Unit || proposedLag.IsElapsed || proposedLag.IsEstimated || minutesPerDay <= 0 ||
            proposedMinutes < storedMinutes || proposedMinutes > int.MaxValue / 10m || (proposedMinutes - storedMinutes) % minutesPerDay != 0 ||
            proposedMinutes * 10 != decimal.Truncate(proposedMinutes * 10)) {
            limit = ProjectDiagnostics.Create("PROJECT_NATIVE_LAG_CHANGE", OfficeDiagnosticSeverity.Warning,
                "A lag change in this native plan can be scheduled from its stored work only when the lag grows by whole workdays and keeps its stored unit.", NativeLagPath);
            return null;
        }

        var settings = options.Snapshot();
        settings.CalculateAssignments = true;
        settings.RejectUnsupportedNativeTiming = true;
        var before = plan.CalculateFromStoredWork(settings, token);
        if (before == null || !plan.MatchesStoredSchedule(before)) return null;
        plan.Dependencies[0].Lag = proposedLag;
        var after = proposedLag.Equals(storedLag) ? before : plan.CalculateFromStoredWork(settings, token);
        int milestoneUid = Dependencies[0].Successor.Uid;
        if (after == null || !SameWorkAndOtherDates(before, after, milestoneUid)) return null;

        var values = proposedLag.Equals(storedLag) && pending == null ? new Dictionary<string, object?>() : LagValues(after, milestoneUid, proposedLag);
        foreach (var date in values.Values.OfType<DateTime>()) _ = ProjectNativeCreation.Date(date);
        return new ProjectScheduleResult(this, Revision, after.Tasks.Select(t => t.WithoutCalculation()), after.Report.Diagnostics) {
            NativeLag = new ProjectNativeLagUpdate(source, Revision + 1, Dependencies[0], values)
        };
    }

    private bool IsNativeLagPlan(ProjectDependency link) =>
        link.Predecessor is ProjectTask predecessor && link.Type == ProjectDependencyType.FinishToStart && link.CrossProject != true &&
        link.CrossProjectName == null && Settings.ScheduleFromStart == true && link.Lag is { IsElapsed: false, IsEstimated: false, Value: >= 0 } &&
        Tasks.Count == 3 && Tasks.Any(task => task.Uid == 0 && task.IsSummary && task.Children.Count == 0) &&
        predecessor.Parent == null && !predecessor.IsSummary && predecessor.IsManual == false && predecessor.IsActive != false &&
        predecessor.Type == ProjectTaskType.FixedUnits && link.Successor.Parent == null && IsNativeLagMilestone(link.Successor);

    private bool IsNativeLagMilestone(ProjectTask task) =>
        task.IsMilestone == true && !task.IsSummary && task.IsManual == false && task.IsActive != false && task.IsNull != true &&
        task.Duration?.Value == 0 && (task.ConstraintType is null or ProjectConstraintType.AsSoonAsPossible) &&
        !task.ConstraintDate.HasValue && !task.Deadline.HasValue && !task.ActualStart.HasValue && !task.ActualFinish.HasValue &&
        !(task.PercentComplete > 0) && !task.Stop.HasValue && !task.Resume.HasValue &&
        Assignments.Count(assignment => assignment.Task == task) == 1 &&
        Assignments.Where(assignment => assignment.Task == task).All(ProjectNativeSchedulingProfile.IsWeeklyMilestonePlaceholder);

    private ProjectScheduleResult? CalculateFromStoredWork(ProjectScheduleOptions options, CancellationToken token) {
        var link = Dependencies[0];
        var scheduler = new ProjectScheduler(this, options, token, explainedDependency: link);
        var schedule = scheduler.Calculate();
        if (schedule.Report.HasErrors) return null;
        var milestone = schedule.Tasks.Single(task => task.TaskUid == link.Successor.Uid);
        return scheduler.ExplainedRestriction is ProjectDependencyLagRestriction restriction &&
            milestone.Start == restriction.EarliestSuccessorStart && milestone.Finish == milestone.Start ? schedule : null;
    }

    private bool MatchesStoredSchedule(ProjectScheduleResult schedule) {
        var task = Dependencies[0].Successor;
        var milestone = schedule.Tasks.Single(t => t.TaskUid == task.Uid);
        var total = schedule.Tasks.Single(t => t.TaskUid == 0);
        var summary = Tasks.GetByUid(0);
        var placeholder = Assignments.Single(assignment => assignment.Task == task);
        return task.Start == milestone.Start && task.Finish == milestone.Finish && task.EarlyStart == milestone.EarlyStart &&
            task.EarlyFinish == milestone.EarlyFinish && task.LateStart == milestone.LateStart && task.LateFinish == milestone.LateFinish &&
            placeholder.Start == milestone.Start && placeholder.Finish == milestone.Finish && Settings.FinishDate == total.Finish &&
            summary.Finish == total.Finish && summary.EarlyFinish == total.EarlyFinish && summary.LateFinish == total.LateFinish &&
            summary.Duration.Equals(total.Duration) && summary.RemainingDuration.Equals(total.Duration);
    }

    private static bool SameWorkAndOtherDates(ProjectScheduleResult first, ProjectScheduleResult second, int milestoneUid) {
        var before = first.Assignments.Single();
        var after = second.Assignments.Single();
        return first.Tasks.Where(Unaffected).Select(Dates).SequenceEqual(second.Tasks.Where(Unaffected).Select(Dates)) &&
            first.Tasks.Select(Slack).SequenceEqual(second.Tasks.Select(Slack)) &&
            first.Tasks.Single(Milestone).Duration.Equals(second.Tasks.Single(Milestone).Duration) &&
            (before.AssignmentUid, before.Start, before.Finish, before.Work.Minutes, before.ActualWork.Minutes) ==
            (after.AssignmentUid, after.Start, after.Finish, after.Work.Minutes, after.ActualWork.Minutes) &&
            before.Intervals.Select(Interval).SequenceEqual(after.Intervals.Select(Interval));

        bool Milestone(ProjectTaskSchedule task) => task.TaskUid == milestoneUid;
        bool Unaffected(ProjectTaskSchedule task) => task.TaskUid != 0 && task.TaskUid != milestoneUid;
        static (int, DateTime, DateTime, DateTime, DateTime, DateTime, DateTime, ProjectDuration) Dates(ProjectTaskSchedule task) =>
            (task.TaskUid, task.Start, task.Finish, task.EarlyStart, task.EarlyFinish, task.LateStart, task.LateFinish, task.Duration);
        static (int, decimal, decimal, bool) Slack(ProjectTaskSchedule task) =>
            (task.TaskUid, task.TotalSlackMinutes, task.FreeSlackMinutes, task.IsCritical);
        static (DateTime, DateTime, decimal, decimal, bool) Interval(ProjectAssignmentInterval interval) =>
            (interval.Start, interval.Finish, interval.Work.Minutes, interval.OvertimeWork.Minutes, interval.IsActual);
    }

    private Dictionary<string, object?> LagValues(ProjectScheduleResult schedule, int milestoneUid, ProjectDuration lag) {
        var total = schedule.Tasks.Single(t => t.TaskUid == 0);
        var milestone = schedule.Tasks.Single(t => t.TaskUid == milestoneUid);
        string task = "/Task[UID=" + milestoneUid + "]";
        string placeholder = "/Assignment[UID=" + Assignments.Single(assignment => assignment.Task?.Uid == milestoneUid).Uid + "]";
        return new Dictionary<string, object?> {
            [NativeLagPath] = lag,
            ["/Settings/FinishDate"] = total.Finish,
            ["/Task[UID=0]/Duration"] = total.Duration,
            ["/Task[UID=0]/RemainingDuration"] = total.Duration,
            ["/Task[UID=0]/Finish"] = total.Finish,
            ["/Task[UID=0]/EarlyFinish"] = total.EarlyFinish,
            ["/Task[UID=0]/LateFinish"] = total.LateFinish,
            [task + "/Start"] = milestone.Start,
            [task + "/Finish"] = milestone.Finish,
            [task + "/EarlyStart"] = milestone.EarlyStart,
            [task + "/EarlyFinish"] = milestone.EarlyFinish,
            [task + "/LateStart"] = milestone.LateStart,
            [task + "/LateFinish"] = milestone.LateFinish,
            [placeholder + "/Start"] = milestone.Start,
            [placeholder + "/Finish"] = milestone.Finish
        };
    }

    // Stored work, costs, slack and baselines stay as Project wrote them.
    private void ApplyNativeLag(ProjectScheduleResult result) {
        var update = result.NativeLag!;
        if (update.ExpectedValues.Count != 0) {
            var total = result.Tasks.Single(t => t.TaskUid == 0);
            var dates = result.Tasks.Single(t => t.TaskUid == update.Dependency.Successor.Uid);
            var milestone = update.Dependency.Successor;
            var summary = Tasks.GetByUid(0);
            var placeholder = Assignments.Single(assignment => assignment.Task == milestone);
            using (BeginUpdate()) {
                Settings.FinishDate = total.Finish;
                summary.Duration = summary.RemainingDuration = total.Duration;
                summary.Finish = total.Finish; summary.EarlyFinish = total.EarlyFinish; summary.LateFinish = total.LateFinish;
                milestone.Start = dates.Start; milestone.Finish = dates.Finish;
                milestone.EarlyStart = dates.EarlyStart; milestone.EarlyFinish = dates.EarlyFinish;
                milestone.LateStart = dates.LateStart; milestone.LateFinish = dates.LateFinish;
                placeholder.Start = dates.Start; placeholder.Finish = dates.Finish;
            }
            QualifiedNativeLagUpdate = new ProjectNativeLagUpdate(update.Source, Revision, update.Dependency, update.ExpectedValues.ToDictionary(p => p.Key, p => p.Value));
        }
        IsScheduleStale = false;
        AreWorkCostTotalsStale = false;
    }
}
