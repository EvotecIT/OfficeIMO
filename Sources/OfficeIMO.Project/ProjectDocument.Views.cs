namespace OfficeIMO.Project;

public sealed partial class ProjectDocument {
    /// <summary>Captures a portable report from a current schedule without changing stored dates or native presentation data.</summary>
    public ProjectView CreateView(ProjectScheduleResult schedule, ProjectViewOptions? options = null, CancellationToken cancellationToken = default) {
        EnsureNotDisposed();
        ArgumentNullException.ThrowIfNull(schedule);
        CheckViewSchedule(schedule);
        return CaptureView(schedule, options, cancellationToken);
    }

    /// <summary>Capture stored task dates and totals without scheduling. Usage and resource filters need a calculated schedule.</summary>
    public ProjectView CreateStoredView(ProjectViewOptions? options = null, CancellationToken cancellationToken = default) {
        EnsureNotDisposed();
        return CaptureView(null, options, cancellationToken);
    }

    private ProjectView CaptureView(ProjectScheduleResult? schedule, ProjectViewOptions? options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        long revision = Revision;
        var input = options ?? new ProjectViewOptions();
        var layout = ProjectViewBuilder.CopyOptions(input);
        var taskSelection = input.TaskUids; var resourceSelection = input.ResourceUids; var columnSelection = input.Columns;
        var taskIds = ProjectViewBuilder.SelectIds(taskSelection, TaskIndex.Keys, Math.Max(layout.MaxRows, TaskIndex.Count), nameof(input.TaskUids));
        var resourceIds = ProjectViewBuilder.SelectIds(resourceSelection, ResourceIndex.Keys, Math.Max(layout.MaxRows, ResourceIndex.Count), nameof(input.ResourceUids));
        var defaultColumns = layout.Kind == ProjectViewKind.Gantt || layout.Kind == ProjectViewKind.ResourceUsage || layout.Kind == ProjectViewKind.ResourceHistogram
            ? new[] { ProjectViewColumn.Uid, ProjectViewColumn.Name }
            : new[] { ProjectViewColumn.Uid, ProjectViewColumn.Name, ProjectViewColumn.Start, ProjectViewColumn.Finish };
        var columns = (columnSelection ?? defaultColumns).Take(17).ToArray();
        if (columns.Length == 0 || columns.Length > 16 || columns.Distinct().Count() != columns.Length || columns.Any(c => !Enum.IsDefined(typeof(ProjectViewColumn), c)))
            throw new ArgumentException("Select between one and sixteen distinct valid columns.", nameof(options));
        // Caller-owned collections can execute code while enumerated.
        EnsureNotDisposed();
        if (revision != Revision || HasActiveUpdate || HasPendingReferences)
            throw new InvalidOperationException("Complete all project edits before capturing a report.");
        if (schedule == null) return StoredTaskView(layout, taskIds, resourceIds, columns, cancellationToken);
        CheckViewSchedule(schedule);
        bool resourceView = layout.Kind == ProjectViewKind.ResourceUsage || layout.Kind == ProjectViewKind.ResourceHistogram;
        if (resourceView) resourceIds = new HashSet<int>(Resources.Where(r =>
            (resourceIds == null || resourceIds.Contains(r.Uid)) && ProjectViewBuilder.Matches(r.Name, layout.NameContains)).Select(r => r.Uid));
        bool usage = resourceView || layout.Kind == ProjectViewKind.TaskUsage;
        if ((usage || resourceIds != null) && !schedule.CalculatedAssignments) throw new ArgumentException("Usage and resource-filtered reports require CalculateAssignments.", nameof(schedule));
        HashSet<int>? resourceTaskIds = null;
        if (!resourceView && resourceIds != null) {
            resourceTaskIds = new HashSet<int>();
            foreach (var assignment in schedule.Assignments.Where(a => resourceIds.Contains(a.ResourceUid))) {
                if (TaskIndex.ContainsKey(0)) resourceTaskIds.Add(0);
                for (var task = TaskIndex[assignment.TaskUid]; task != null; task = task.Parent) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!resourceTaskIds.Add(task.Uid)) break;
                }
            }
        }
        var selected = schedule.Tasks.Where(t => (taskIds == null || taskIds.Contains(t.TaskUid))
            && (resourceTaskIds == null || resourceTaskIds.Contains(t.TaskUid))
            && (layout.IncludeSummaries || !t.IsSummary) && (!layout.CriticalOnly || t.IsCritical)
            && (resourceView || ProjectViewBuilder.Matches(TaskIndex[t.TaskUid].Name, layout.NameContains))).ToArray();
        if (!resourceView && selected.Length > layout.MaxRows) throw new InvalidOperationException("The selected task count exceeds MaxRows.");
        var selectedIds = new HashSet<int>(selected.Select(t => t.TaskUid));
        var criticalIds = layout.CriticalOnly ? new HashSet<int>(schedule.Tasks.Where(t => t.IsCritical).Select(t => t.TaskUid)) : null;
        IEnumerable<ProjectAssignmentSchedule> assignmentSelection = schedule.Assignments;
        if (resourceView) assignmentSelection = assignmentSelection.Where(a => selectedIds.Contains(a.TaskUid));
        var assignments = assignmentSelection.Where(a => (criticalIds == null || criticalIds.Contains(a.TaskUid))
            && (resourceIds == null || resourceIds.Contains(a.ResourceUid))).ToArray();
        var buckets = ProjectViewBuilder.Buckets(layout, resourceView
            ? assignments.Select(a => (a.Start, a.Finish)).ToArray() : selected.Select(t => (t.Start, t.Finish)).ToArray());
        var rows = new List<ProjectViewRow>(); long intervalVisits = 0;
        if (resourceView) {
            var byResource = assignments.ToLookup(a => a.ResourceUid);
            foreach (var resource in Resources) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!resourceIds!.Contains(resource.Uid)) continue;
                var allocations = byResource[resource.Uid].ToArray();
                bool labor = (resource.Type ?? ProjectResourceType.Work) == ProjectResourceType.Work;
                ProjectViewBuilder.CheckCells(rows.Count + 1, buckets.Length, layout);
                rows.Add(new ProjectViewRow(resource.Uid, resource.Name ?? "", "", allocations.Length == 0 ? null : allocations.Min(a => a.Start),
                    allocations.Length == 0 ? null : allocations.Max(a => a.Finish), labor ? allocations.Sum(a => a.Work.Minutes) / 60m : (decimal?)null,
                    allocations.Any(a => !a.Cost.HasValue) ? null : allocations.Sum(a => a.Cost), null, false, false, null, null,
                    ProjectViewBuilder.WorkBuckets(labor ? allocations : Array.Empty<ProjectAssignmentSchedule>(), buckets, cancellationToken, ref intervalVisits, layout.MaxIntervalVisits)));
            }
        } else {
            var criticalTotals = layout.CriticalOnly && resourceIds == null
                ? CriticalViewTotals(schedule, selectedIds, layout, cancellationToken) : null;
            var contributions = new Dictionary<int, List<ProjectAssignmentSchedule>>(); int contributionCount = 0;
            foreach (var allocation in assignments) {
                bool projectSummaryVisited = false;
                for (var owner = TaskIndex[allocation.TaskUid]; owner != null; owner = owner.Parent) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!selectedIds.Contains(owner.Uid)) continue;
                    if (owner.Uid == 0) projectSummaryVisited = true;
                    if (++contributionCount > layout.MaxCells) throw new InvalidOperationException("Report assignment aggregation exceeds MaxCells.");
                    if (!contributions.TryGetValue(owner.Uid, out var values)) contributions.Add(owner.Uid, values = new List<ProjectAssignmentSchedule>());
                    values.Add(allocation);
                }
                if (!projectSummaryVisited && selectedIds.Contains(0)) {
                    if (++contributionCount > layout.MaxCells) throw new InvalidOperationException("Report assignment aggregation exceeds MaxCells.");
                    if (!contributions.TryGetValue(0, out var values)) contributions.Add(0, values = new List<ProjectAssignmentSchedule>());
                    values.Add(allocation);
                }
            }
            foreach (var result in selected) {
                cancellationToken.ThrowIfCancellationRequested();
                var task = TaskIndex[result.TaskUid];
                var baseline = layout.BaselineNumber.HasValue ? task.Baselines.FirstOrDefault(b => b.Number == layout.BaselineNumber) : null;
                ProjectViewBuilder.CheckCells(rows.Count + 1, buckets.Length, layout);
                // Summary buckets include descendant assignments even when their child rows are hidden.
                IEnumerable<ProjectAssignmentSchedule> rowAssignments = contributions.TryGetValue(result.TaskUid, out var values) ? values : Array.Empty<ProjectAssignmentSchedule>();
                var labor = rowAssignments.Where(a => (ResourceIndex[a.ResourceUid].Type ?? ProjectResourceType.Work) == ProjectResourceType.Work).ToArray();
                decimal? cost = resourceIds != null
                    ? rowAssignments.Any(a => !a.Cost.HasValue) ? null : rowAssignments.Sum(a => a.Cost)
                    : criticalTotals != null ? criticalTotals[result.TaskUid].Cost
                    : result.Calculation?.Cost ?? (schedule.CalculatedAssignments ? null : task.Cost);
                decimal? workHours = resourceIds != null ? labor.Sum(a => a.Work.Minutes) / 60m
                    : criticalTotals != null ? criticalTotals[result.TaskUid].WorkMinutes / 60m
                    : (result.Calculation?.Work ?? task.Work)?.Minutes / 60m;
                rows.Add(new ProjectViewRow(task.Uid, task.Name ?? "", layout.Grouping == ProjectViewGrouping.ParentTask ? task.Parent?.Name ?? "Root tasks" : "",
                    result.Start, result.Finish, workHours,
                    cost, result.Calculation?.PercentComplete ?? task.PercentComplete,
                    result.IsCritical, result.IsSummary, baseline?.Start, baseline?.Finish,
                    ProjectViewBuilder.WorkBuckets(labor, buckets, cancellationToken, ref intervalVisits, layout.MaxIntervalVisits)));
            }
        }
        CheckViewSchedule(schedule);
        return FinishView(layout, columns, rows, buckets, resourceView, cancellationToken);
    }

    private ProjectView StoredTaskView(ProjectViewOptions layout, HashSet<int>? taskIds, HashSet<int>? resourceIds,
        ProjectViewColumn[] columns, CancellationToken cancellationToken) {
        if (resourceIds != null || layout.Kind is ProjectViewKind.ResourceHistogram or ProjectViewKind.ResourceUsage or ProjectViewKind.TaskUsage)
            throw new ArgumentException("Usage and resource selections require a calculated assignment schedule.");
        var rows = new List<ProjectViewRow>();
        var spans = new List<(DateTime Start, DateTime Finish)>();
        foreach (var task in AllTasks) {
            cancellationToken.ThrowIfCancellationRequested();
            if (task.IsNull == true || (taskIds != null && !taskIds.Contains(task.Uid)) ||
                (!layout.IncludeSummaries && task.IsSummary) || (layout.CriticalOnly && task.IsCritical != true) ||
                !ProjectViewBuilder.Matches(task.Name, layout.NameContains)) continue;
            ProjectViewBuilder.CheckCells(rows.Count + 1, 0, layout);
            if (task.Start is DateTime start && task.Finish is DateTime finish) {
                if (finish < start) throw new InvalidDataException($"Task {task.Uid} finishes before its stored start.");
                spans.Add((start, finish));
            }
            var baseline = layout.BaselineNumber.HasValue ? task.Baselines.FirstOrDefault(b => b.Number == layout.BaselineNumber) : null;
            rows.Add(new ProjectViewRow(task.Uid, task.Name ?? "", layout.Grouping == ProjectViewGrouping.ParentTask ? task.Parent?.Name ?? "Root tasks" : "",
                task.Start, task.Finish, task.Work?.Minutes / 60m, task.Cost, task.PercentComplete, task.IsCritical == true, task.IsSummary,
                baseline?.Start, baseline?.Finish, Array.Empty<decimal>()));
        }
        var buckets = ProjectViewBuilder.Buckets(layout, spans.ToArray());
        ProjectViewBuilder.CheckCells(rows.Count, buckets.Length, layout);
        return FinishView(layout, columns, rows, buckets, false, cancellationToken);
    }

    private ProjectView FinishView(ProjectViewOptions layout, ProjectViewColumn[] columns, List<ProjectViewRow> rows,
        ProjectViewBucket[] buckets, bool resourceView, CancellationToken cancellationToken) {
        if (layout.Grouping != ProjectViewGrouping.None) rows = rows.OrderBy(r => r.Group, StringComparer.Ordinal).ToList();
        var included = new HashSet<int>(rows.Select(r => r.Uid));
        var links = resourceView ? Array.Empty<ProjectViewLink>() : Dependencies.Where(d => d.Predecessor != null && d.CrossProject != true
            && included.Contains(d.Predecessor.Uid) && included.Contains(d.Successor.Uid))
            .Select(d => new ProjectViewLink(d.Predecessor!.Uid, d.Successor.Uid, d.Type ?? ProjectDependencyType.FinishToStart,
                d.Lag, d.LagPercent, d.LagPercentIsElapsed, d.LagPercentIsEstimated)).ToArray();
        cancellationToken.ThrowIfCancellationRequested();
        var diagnostics = NativeSource == null ? Array.Empty<OfficeDiagnostic>() : new[] {
            ProjectDiagnostics.Create("PROJECT_VIEW_NATIVE_PRESENTATION", OfficeDiagnosticSeverity.Warning,
                "Native saved view tables, filters, formatting and graphical indicator tables are not interpreted. This report uses the explicit portable layout options.", "/Project/Views", true)
        };
        return new ProjectView(Title ?? Name ?? "Project report", Revision, layout, columns, rows.ToArray(), buckets, links, diagnostics);
    }

    private Dictionary<int, (decimal? WorkMinutes, decimal? Cost)> CriticalViewTotals(ProjectScheduleResult schedule,
        HashSet<int> selectedIds, ProjectViewOptions layout, CancellationToken token) {
        var totals = selectedIds.ToDictionary(uid => uid, _ => ((decimal?)0m, (decimal?)0m));
        int visits = 0;
        foreach (var result in schedule.Tasks.Where(t => t.IsCritical)) {
            var task = TaskIndex[result.TaskUid];
            decimal? work = result.IsSummary ? 0m : (result.Calculation?.Work ?? task.Work)?.Minutes;
            decimal? cost = result.IsSummary ? task.FixedCost ?? 0m
                : result.Calculation?.Cost ?? (schedule.CalculatedAssignments ? null : task.Cost);
            bool projectSummaryVisited = false;
            void Add(int uid) {
                var current = totals[uid]; totals[uid] = (current.Item1 + work, current.Item2 + cost);
            }
            for (var owner = task; owner != null; owner = owner.Parent) {
                token.ThrowIfCancellationRequested();
                if (++visits > layout.MaxCells) throw new InvalidOperationException("Critical task aggregation exceeds MaxCells.");
                if (owner.Uid == 0) projectSummaryVisited = true;
                if (selectedIds.Contains(owner.Uid)) Add(owner.Uid);
            }
            if (!projectSummaryVisited && selectedIds.Contains(0)) Add(0);
        }
        return totals;
    }

    private void CheckViewSchedule(ProjectScheduleResult schedule) {
        EnsureNotDisposed();
        if (HasActiveUpdate || schedule.Document != this || schedule.ModelRevision != Revision)
            throw new InvalidOperationException("Report creation requires a schedule for the current document revision outside an update scope.");
        schedule.Report.ThrowIfErrors();
        foreach (var source in schedule.ExternalSources) source.ValidateCurrent();
    }
}
