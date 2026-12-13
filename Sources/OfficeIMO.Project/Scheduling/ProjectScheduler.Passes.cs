namespace OfficeIMO.Project;

internal sealed partial class ProjectScheduler {
    private void Forward(DateTime origin) {
        ProjectCalendarMath.Local(origin);
        foreach (var node in _order) {
            _token.ThrowIfCancellationRequested();
            var task = node.Task;
            var trace = Trace(node, late: false);
            if (task.IsManual == true) {
                trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Manual, task.Start, task.Finish));
                node.EarlyAnchor = node.BeforeLevelingAnchor = node.EarlyStart = task.Start!.Value;
                node.EarlyFinish = task.Finish!.Value;
                if (node.Allocation != null) node.Minutes = node.Allocation.Build(node.EarlyAnchor, true).Duration;
                continue;
            }
            // In a finish-scheduled plan with separate paths, a late root starts
            // its own forward pass at the bound established by the backward pass.
            DateTime boundary = _document.Settings.ScheduleFromStart == false && _document.Settings.MultipleCriticalPaths == true &&
                node.In.Count == 0 && UsesLateDates(node) ? node.LateStart : origin;
            DateTime start = Snap(node, boundary, true);
            if (node.In.Count == 0) {
                trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.ProjectBoundary, boundary, null));
                if (start != boundary) trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Calendar, start, null));
            }
            bool hasDependencyBound = false;
            foreach (var link in node.In) {
                var predecessor = PredecessorBounds(link, true);
                DateTime bound = Lag(link, FromFinish(link) ? predecessor.Finish : predecessor.Start, false, out decimal lagMinutes);
                if (link == _explainedDependency)
                    ExplainedRestriction = new ProjectDependencyLagRestriction(predecessor.Finish, lagMinutes, bound);
                DateTime candidate = ToFinish(link) ? Add(node, bound, -node.Minutes) : bound;
                if (!hasDependencyBound || candidate >= start)
                    trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Dependency, candidate, null,
                        link.Predecessor?.Uid ?? link.SourcePredecessorUid, link, lagMinutes));
                start = hasDependencyBound ? Max(start, candidate) : candidate;
                hasDependencyBound = true;
            }
            if (task.ConstraintDate.HasValue) {
                var previous = start;
                var date = task.ConstraintDate.Value;
                switch (task.ConstraintType) {
                    case ProjectConstraintType.StartNoEarlierThan: start = Max(start, date); break;
                    case ProjectConstraintType.FinishNoEarlierThan:
                        DateTime finishBoundStart = Add(node, date, -node.Minutes);
                        if (Add(node, finishBoundStart, node.Minutes) < date) finishBoundStart = Snap(node, date, false);
                        start = Max(start, finishBoundStart);
                        break;
                    case ProjectConstraintType.MustStartOn: start = date; break;
                    case ProjectConstraintType.MustFinishOn: start = Add(node, date, -node.Minutes); break;
                }
                if (start != previous || task.ConstraintType is ProjectConstraintType.MustStartOn or ProjectConstraintType.MustFinishOn)
                    trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Constraint, start, null, constraint: task.ConstraintType));
            }
            // Elapsed delay begins at the first eligible working instant, even after a Friday finish.
            var eligible = Snap(node, start, true);
            if (start != eligible) trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Calendar, eligible, null));
            node.BeforeLevelingAnchor = start = eligible;
            if (task.LevelingDelay is ProjectDuration leveling && leveling.Value > 0) {
                decimal delay = leveling.Minutes(ProjectXmlValue.MinutesPerUnit(leveling.Unit, leveling.IsElapsed, _document));
                start = leveling.IsElapsed ? start.Add(ProjectXmlValue.MinutesToSpan(delay)) : node.Calendar.Add(start, delay);
            }
            if (_notBefore != null && _notBefore.TryGetValue(task.Uid, out var minimum)) start = Max(start, minimum);
            node.EarlyStart = Snap(node, start, true); node.EarlyFinish = Add(node, node.EarlyStart, node.Minutes);
            if (start != node.BeforeLevelingAnchor) trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Leveling, start, null));
            if (node.EarlyStart != start) trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Calendar, node.EarlyStart, null));
            node.EarlyAnchor = node.EarlyStart;
            if (node.Allocation != null) {
                var allocation = node.Allocation.Build(node.EarlyStart, true);
                node.EarlyStart = allocation.Start; node.EarlyFinish = allocation.Finish; node.Minutes = allocation.Duration;
            }
            // An explicitly early terminal task acquires its own finish after
            // the backward pass. Its predecessors keep their original late bounds.
            if (_document.Settings.ScheduleFromStart == false && IsPathEnd(node) &&
                !UsesLateDates(node) && !task.Deadline.HasValue) {
                node.LateStart = node.EarlyStart;
                node.LateFinish = node.EarlyFinish;
            }
        }
    }
    private bool IsPathEnd(Node node) => _document.Settings.MultipleCriticalPaths == true && node.Out.Count == 0;

    private void Backward(DateTime horizon, bool bindEarlySuccessors = false) {
        ProjectCalendarMath.Local(horizon);
        foreach (var node in _order.AsEnumerable().Reverse()) {
            _token.ThrowIfCancellationRequested();
            var task = node.Task;
            if (bindEarlySuccessors) {
                if (!UsesLateDates(node)) continue;
                node.Decisions?.Clear();
            }
            var trace = Trace(node, late: true);
            if (task.IsManual == true) {
                trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Manual, task.Start, task.Finish));
                node.LateAnchor = node.LateStart = task.Start!.Value; node.LateFinish = task.Finish!.Value;
                if (node.Allocation != null) node.Minutes = node.Allocation.Build(node.LateAnchor, true).Duration;
                continue;
            }
            if (node.Allocation?.HasActuals == true) {
                trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Actuals, node.EarlyStart, node.EarlyFinish));
                node.LateStart = node.EarlyStart; node.LateFinish = node.EarlyFinish; node.LateAnchor = node.EarlyAnchor;
                continue;
            }
            bool pathEnd = IsPathEnd(node) && _document.Settings.ScheduleFromStart != false;
            DateTime boundary = pathEnd && !task.Deadline.HasValue ? node.EarlyFinish : horizon;
            DateTime finish = Snap(node, boundary, false);
            trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.ProjectBoundary, null, boundary));
            if (finish != boundary) trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Calendar, null, finish));
            if (task.Deadline.HasValue && task.Deadline.Value <= finish) {
                finish = pathEnd && task.Deadline.Value < node.EarlyFinish ? node.EarlyFinish : task.Deadline.Value;
                trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Deadline, null, finish));
            }
            // Percentage lags need assignment-derived effort duration before predecessor inversion.
            if (node.Allocation != null && node.Out.Any(link => link.LagPercent.HasValue))
                node.Minutes = node.Allocation.Build(finish, false).Duration;
            foreach (var link in node.Out) {
                var successor = _nodes[link.Successor];
                bool early = bindEarlySuccessors && !UsesLateDates(successor);
                DateTime target = BeforeDelay(successor, ToFinish(link), late: true);
                if (early) target = Min(target, ToFinish(link) ? successor.EarlyFinish : successor.BeforeLevelingAnchor);
                DateTime bound = Lag(link, target, true, out decimal reverseLag);
                DateTime candidate = FromFinish(link) ? bound : Add(node, bound, node.Minutes);
                if (candidate <= finish) trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Dependency,
                    null, candidate, link.Successor.Uid, link, -reverseLag));
                finish = Min(finish, candidate);
            }
            if (task.ConstraintDate.HasValue) {
                var previous = finish;
                var date = task.ConstraintDate.Value;
                switch (task.ConstraintType) {
                    case ProjectConstraintType.StartNoLaterThan: finish = Min(finish, Add(node, Snap(node, date, false), node.Minutes)); break;
                    case ProjectConstraintType.FinishNoLaterThan: finish = Min(finish, date); break;
                    case ProjectConstraintType.MustStartOn: finish = Add(node, date, node.Minutes); break;
                    case ProjectConstraintType.MustFinishOn: finish = date; break;
                }
                if (finish != previous || task.ConstraintType is ProjectConstraintType.MustStartOn or ProjectConstraintType.MustFinishOn)
                    trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Constraint, null, finish, constraint: task.ConstraintType));
            }
            node.LateFinish = Snap(node, finish, false); node.LateStart = Add(node, node.LateFinish, -node.Minutes);
            if (finish != node.LateFinish) trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Calendar, null, node.LateFinish));
            node.LateAnchor = node.LateStart;
            if (node.Allocation != null) {
                var allocation = node.Allocation.Build(node.LateFinish, false);
                node.LateStart = allocation.Start; node.LateFinish = allocation.Finish; node.Minutes = allocation.Duration;
                node.LateAnchor = allocation.Start;
            }
            if (task.ConstraintType == ProjectConstraintType.StartNoLaterThan && task.ConstraintDate.HasValue) {
                DateTime bound = Snap(node, task.ConstraintDate.Value, false);
                if (node.LateStart > bound) {
                    trace?.Add(new ProjectScheduleDecision(ProjectScheduleRule.Constraint, bound, null, constraint: task.ConstraintType));
                    if (node.Allocation == null) {
                        node.LateAnchor = node.LateStart = bound;
                        node.LateFinish = Add(node, bound, node.Minutes);
                    } else {
                        var allocation = node.Allocation.Build(bound, true);
                        node.LateStart = allocation.Start; node.LateFinish = allocation.Finish; node.Minutes = allocation.Duration;
                        node.LateAnchor = bound;
                    }
                }
            }
        }
    }
    private void CheckFinalBounds() {
        foreach (var node in _order) {
            _token.ThrowIfCancellationRequested();
            var task = node.Task;
            if (task.ConstraintDate is DateTime date) {
                bool conflict = task.ConstraintType switch {
                    ProjectConstraintType.MustStartOn => node.Start != date,
                    ProjectConstraintType.MustFinishOn => node.Finish != date,
                    ProjectConstraintType.StartNoEarlierThan => node.Start < date,
                    ProjectConstraintType.StartNoLaterThan => node.Start > date && (node.Elapsed || node.Calendar.Between(date, node.Start) > 0),
                    ProjectConstraintType.FinishNoEarlierThan => node.Finish < date,
                    ProjectConstraintType.FinishNoLaterThan => node.Finish > date,
                    _ => false
                };
                if (conflict) Error("PROJECT_CONSTRAINT_CONFLICT", "The calculated dates cannot satisfy the task's date constraint.", task);
            }
            foreach (var link in node.In) {
                var predecessor = PredecessorBounds(link, false);
                DateTime bound = Lag(link, FromFinish(link) ? predecessor.Finish : predecessor.Start, false);
                DateTime target = ToFinish(link) ? node.Finish : node.Start;
                // A finish at one shift boundary and the following shift's start represent the same working-time boundary.
                if (target < bound && (node.Elapsed || node.Calendar.Between(target, bound) > 0))
                    Error("PROJECT_DEPENDENCY_CONFLICT", "A manual date or hard/late constraint conflicts with a predecessor bound.", task);
            }
            if (task.Deadline.HasValue && node.Finish > task.Deadline.Value)
                _diagnostics.Add(ProjectDiagnostics.Create("PROJECT_DEADLINE_MISSED", OfficeDiagnosticSeverity.Warning,
                    "The proposed finish exceeds the deadline; total float includes this target.", "/Task[UID=" + task.Uid + "]"));
        }
    }
    private DateTime BeforeDelay(Node node, bool finish, bool late) {
        var date = finish ? (late ? node.LateFinish : node.Finish) : (late ? node.LateStart : node.Start);
        if (node.Task.LevelingDelay is not ProjectDuration delay || delay.Value <= 0 || node.Task.IsManual == true) return date;
        // A start bound with no float must keep its original eligible start.
        // Subtracting elapsed time from a Monday snap can land on Sunday and
        // incorrectly grant an extra working day to the predecessor.
        if (!finish && delay.IsElapsed && node.EarlyStart == node.LateStart && date == node.EarlyStart)
            return node.BeforeLevelingAnchor;
        decimal minutes = delay.Minutes(ProjectXmlValue.MinutesPerUnit(delay.Unit, delay.IsElapsed, _document));
        return delay.IsElapsed ? date.Subtract(ProjectXmlValue.MinutesToSpan(minutes)) : node.Calendar.Add(date, -minutes);
    }

    private IEnumerable<ProjectTaskSchedule> BuildResults(DateTime horizon) {
        var results = new Dictionary<ProjectTask, ProjectTaskSchedule>();
        foreach (var node in _order) {
            _token.ThrowIfCancellationRequested();
            decimal total = _document.Settings.ScheduleFromStart != false && node.Task.ConstraintType == ProjectConstraintType.AsLateAsPossible ? 0m : MinutesBetween(node, node.EarlyStart, node.LateStart);
            if (node.Allocation != null) node.Plan = node.Allocation.Build(node.PlanAnchor, true, true);
            if (node.Plan != null && (node.Plan.Start != node.Start || node.Plan.Finish != node.Finish))
                Error("PROJECT_ASSIGNMENT_BOUND_CONFLICT", "Final assignment intervals differ from the task boundaries established by scheduling.", node.Task);
            decimal free = IsPathEnd(node) && !node.Task.Deadline.HasValue ? 0m : MinutesBetween(node, node.Finish, horizon);
            foreach (var link in node.Out) {
                var successor = _nodes[link.Successor];
                DateTime bound = Lag(link, BeforeDelay(successor, ToFinish(link), late: false), true);
                DateTime anchor = FromFinish(link) ? node.Finish : node.Start;
                free = Math.Min(free, MinutesBetween(node, anchor, bound));
            }
            if (node.Task.Deadline is DateTime deadline && deadline < horizon)
                free = Math.Min(free, deadline <= node.Finish ? 0m : MinutesBetween(node, node.Finish, deadline));
            if (node.Task.ConstraintType is ProjectConstraintType.MustStartOn or ProjectConstraintType.MustFinishOn) free = 0;
            else if (node.Task.ConstraintType is ProjectConstraintType.StartNoLaterThan or ProjectConstraintType.FinishNoLaterThan) free = Math.Min(free, total);
            results.Add(node.Task, new ProjectTaskSchedule(node.Task.Uid, node.Start, node.Finish,
                node.Task.LevelingDelay?.Value > 0 ? node.BeforeLevelingAnchor : node.EarlyStart, node.EarlyFinish,
                node.LateStart, node.LateFinish, total, free, total <= _criticalSlackMinutes, false,
                ResultDuration(node.Task, node.Plan?.Duration ?? node.Minutes, node.Elapsed), node.Plan == null ? null : node.Allocation!.Totals(node.Plan),
                node.BeforeLevelingAnchor, node.EarlyAnchor, FinalDecisions(node)));
        }
        var all = _document.AllTasks.ToArray();
        // Source order does not constrain the project summary; calculate it after ordinary summaries.
        foreach (var task in all.AsEnumerable().Reverse().Where(t => t.Uid != 0).Concat(all.Where(t => t.Uid == 0))) {
            _token.ThrowIfCancellationRequested();
            if (!task.IsSummary || task.IsActive == false) continue;
            var children = (task.Uid == 0 ? _document.Tasks.Where(t => t.Uid != 0) : task.Children).Where(results.ContainsKey).Select(t => results[t]).ToArray();
            if (children.Length == 0) continue;
            var calendar = CalendarMath(new[] { task.Calendar ?? _document.Calendar ?? throw new InvalidOperationException("Summary rollup requires a project calendar.") });
            var start = children.Min(c => c.Start);
            var finish = children.Max(c => c.Finish);
            var earlyStart = children.Min(c => c.EarlyStart);
            var earlyFinish = children.Max(c => c.EarlyFinish);
            var lateStart = children.Min(c => c.LateStart);
            var lateFinish = children.Max(c => c.LateFinish);
            decimal summaryMinutes = calendar.Between(start, finish);
            // The limiting start and finish may belong to different children. A link inside
            // the summary can exhaust a child's free slack while leaving the whole span movable.
            decimal total = Math.Min(calendar.Between(earlyStart, lateStart), calendar.Between(earlyFinish, lateFinish));
            results.Add(task, new ProjectTaskSchedule(task.Uid, start, finish, earlyStart, earlyFinish, lateStart, lateFinish,
                total, Math.Max(0m, total), total <= _criticalSlackMinutes, true,
                ResultDuration(task, summaryMinutes, false), _options.CalculateAssignments ? SummaryTotals(task, children, summaryMinutes) : null,
                decisions: SummaryDecisions(children)));
        }
        return all.Where(results.ContainsKey).Select(t => results[t]).ToArray();
    }
    private ProjectTaskWorkSchedule SummaryTotals(ProjectTask task, ProjectTaskSchedule[] children, decimal duration) {
        var totals = children.Select(c => c.Calculation!).ToArray();
        var work = ProjectWork.Sum(totals.Select(c => c.Work)); var actual = ProjectWork.Sum(totals.Select(c => c.ActualWork));
        var actualDuration = ProjectWork.Sum(totals.Select(c => ProjectWork.FromMinutes(c.ActualDuration.Value)));
        var childDuration = ProjectWork.Add(actualDuration, ProjectWork.Sum(totals.Select(c => ProjectWork.FromMinutes(c.RemainingDuration.Value))));
        bool completed = totals.All(c => c.PercentComplete == 100);
        bool hasActuals = task.ActualStart.HasValue || task.ActualFinish.HasValue || task.ActualDuration?.Value > 0 || totals.Any(c => c.HasActuals);
        decimal? cost = null, actualCost = null;
        if (!IsWeeklyNativePreview) {
            decimal fraction = childDuration.Minutes == 0 ? completed ? 1m : 0m : ProjectWorkEquation.Units(actualDuration, childDuration.Minutes).Value;
            decimal fixedCost = task.FixedCost ?? 0m;
            decimal actualFixed = (task.FixedCostAccrual ?? ProjectCostAccrual.Prorated) switch {
                ProjectCostAccrual.Start => hasActuals ? fixedCost : 0m,
                ProjectCostAccrual.End => fraction == 1m ? fixedCost : 0m,
                _ => fixedCost * fraction
            };
            cost = totals.All(c => c.Cost.HasValue) ? totals.Sum(c => c.Cost!.Value) + fixedCost : (decimal?)null;
            actualCost = totals.All(c => c.ActualCost.HasValue) ? totals.Sum(c => c.ActualCost!.Value) + actualFixed : (decimal?)null;
            if (!_options.RecalculateActualCosts && task.ActualCost.HasValue) {
                if (cost.HasValue && actualCost.HasValue) cost += task.ActualCost.Value - actualCost.Value;
                actualCost = task.ActualCost;
            }
        }
        decimal summaryActual = childDuration.Minutes == 0 ? completed ? duration : 0m :
            ProjectTimeUnits.ScaleMinutesByRatio(duration, actualDuration.Minutes, childDuration.Minutes);
        return new ProjectTaskWorkSchedule(work, actual, ProjectWork.Subtract(work, actual), summaryActual, ProjectTimeUnits.SubtractMinutes(duration, summaryActual),
            cost, actualCost, task.PhysicalPercentComplete, completed: completed, hasActuals: hasActuals);
    }
    private static decimal MinutesBetween(Node node, DateTime start, DateTime finish) => node.Elapsed
        ? (finish.Ticks - start.Ticks) / (decimal)TimeSpan.TicksPerMinute : node.Calendar.Between(start, finish);
    private ProjectDuration ResultDuration(ProjectTask task, decimal minutes, bool elapsed) {
        var duration = _options.DurationFor(task);
        var unit = duration?.Unit ?? ProjectDurationUnit.Day;
        return ProjectDuration.FromMinutes(minutes, unit, elapsed, duration?.IsEstimated ?? false, ProjectXmlValue.MinutesPerUnit(unit, elapsed, _document));
    }
}
