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
        foreach (var task in AllTasks) {
            token.ThrowIfCancellationRequested();
            if (ProjectXmlCodec.RequiresRemainingDurationDefault(this, task)) defaults.Add(task.Uid);
        }
        if (defaults.Count == 0) return RestoreState(Clone(cancellationToken: token));
        // Undo the XML-only import default before either calculation. Refuse all other losses.
        options.Format = ProjectFileFormat.Xml;
        var report = AssessSave(options, token);
        report.ThrowIfErrors();
        if (report.Diagnostics.Any(d => d.LossKind != OfficeConversionLossKind.None && d.Code != "PROJECT_XML_REMAINING_DURATION_DEFAULT"))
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
        if (scenario.HasPendingReferences)
            throw new InvalidOperationException("Resolve pending scenario references before comparison.");
        foreach (var task in scenario.AllTasks) {
            cancellationToken.ThrowIfCancellationRequested();
            if (identities.TryGetValue(task.Uid, out var previous) && previous != task)
                throw new InvalidOperationException("A scenario cannot reuse a deleted task UID.");
        }
        var after = scenario.CalculateSchedule(settings, cancellationToken);
        after.Report.ThrowIfErrors();
        EnsureNotDisposed();
        if (Revision != revision || HasActiveUpdate || HasPendingReferences)
            throw new InvalidOperationException("The source project changed during the scenario.");
        var edited = new ProjectComparisonIndex(scenario, cancellationToken);
        var edits = initial.ChangesTo(edited, cancellationToken).ToList().AsReadOnly();
        return new ProjectScenarioResult(revision, before, after, edits, cancellationToken);
    }
}
