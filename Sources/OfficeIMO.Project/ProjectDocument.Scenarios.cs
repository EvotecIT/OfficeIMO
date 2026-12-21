namespace OfficeIMO.Project;

public sealed partial class ProjectDocument {
    private ProjectDocument CreateAnalysisCopy(CancellationToken token) {
        ProjectDocument RestoreState(ProjectDocument document) {
            BaselineSavedAt.CopyTo(document.BaselineSavedAt, 0);
            document.IsScheduleStale = IsScheduleStale;
            document.AreWorkCostTotalsStale = AreWorkCostTotalsStale;
            return document;
        }
        var options = new ProjectSaveOptions();
        if (ResolveFormat(options) != ProjectFileFormat.Xml) return RestoreState(Clone(cancellationToken: token));
        var defaults = new List<int>();
        bool hasMissingRemainingDuration = false;
        var tasksWithAssignmentProgress = ProjectXmlCodec.TasksWithAssignmentProgress(this, token);
        foreach (var task in AllTasks) {
            token.ThrowIfCancellationRequested();
            if (!ProjectXmlCodec.NeedsRemainingDuration(this, task)) continue;
            hasMissingRemainingDuration = true;
            if (!ProjectXmlCodec.HasProgress(task, tasksWithAssignmentProgress))
                defaults.Add(task.Uid);
        }
        if (!hasMissingRemainingDuration) return RestoreState(Clone(cancellationToken: token));
        // The analysis copy keeps missing remaining durations, including those Project would reinterpret.
        options.Format = ProjectFileFormat.Xml;
        var report = AssessSave(options, token);
        report.ThrowIfErrors();
        if (report.Diagnostics.Any(d => d.LossKind != OfficeConversionLossKind.None &&
            d.Code is not ("PROJECT_XML_REMAINING_DURATION_DEFAULT" or "PROJECT_XML_REMAINING_DURATION_REQUIRED")))
            report.ThrowIfLoss();
        options.LossPolicy = OfficeLossPolicy.Report;
        var copy = Clone(options, cancellationToken: token);
        try {
            foreach (int uid in defaults) {
                token.ThrowIfCancellationRequested();
                copy.Tasks.GetByUid(uid).RemainingDuration = null;
            }
            return RestoreState(copy);
        } catch {
            copy.Dispose();
            throw;
        }
    }

    /// <summary>
    /// Compares schedules before and after an edit on a detached copy. The callback
    /// runs synchronously and must finish its updates before returning. Both passes calculate
    /// assignments by default. Supply schedule options to select another calculation profile.
    /// </summary>
    public ProjectScenarioResult PreviewScenario(Action<ProjectDocument> edit, ProjectScheduleOptions? options = null,
        CancellationToken cancellationToken = default) {
        if (edit == null) throw new ArgumentNullException(nameof(edit));
        cancellationToken.ThrowIfCancellationRequested();
        EnsureNotDisposed();
        long revision = Revision;
        var settings = options?.Snapshot() ?? new ProjectScheduleOptions { CalculateAssignments = true };
        using var scenario = CreateAnalysisCopy(cancellationToken);
        var before = scenario.CalculateSchedule(settings.Snapshot(includeDurations: false), cancellationToken);
        before.Report.ThrowIfErrors();
        var initial = new ProjectComparisonIndex(scenario, cancellationToken);
        var identities = scenario.AllTasks.ToDictionary(t => t.Uid);
        cancellationToken.ThrowIfCancellationRequested();
        edit(scenario);
        cancellationToken.ThrowIfCancellationRequested();
        foreach (var task in scenario.AllTasks) {
            cancellationToken.ThrowIfCancellationRequested();
            if (identities.TryGetValue(task.Uid, out var previous) && previous != task)
                throw new InvalidOperationException("A scenario cannot reuse a deleted task UID.");
        }
        var after = scenario.CalculateSchedule(settings, cancellationToken);
        after.Report.ThrowIfErrors();
        EnsureNotDisposed();
        if (Revision != revision || HasActiveUpdate)
            throw new InvalidOperationException("The source project changed during the scenario.");
        var edited = new ProjectComparisonIndex(scenario, cancellationToken);
        var edits = initial.ChangesTo(edited, cancellationToken).ToList().AsReadOnly();
        return new ProjectScenarioResult(revision, before, after, edits, cancellationToken);
    }
}
