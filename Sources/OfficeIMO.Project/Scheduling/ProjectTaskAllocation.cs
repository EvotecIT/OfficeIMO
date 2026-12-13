namespace OfficeIMO.Project;

/// <summary>Canonical assignment-based task arithmetic shared by ordinary scheduling and explicit leveling.</summary>
internal sealed partial class ProjectTaskAllocation {
    private readonly ProjectTask _task;
    private readonly ProjectDocument _document;
    private readonly ProjectScheduleOptions _options;
    private readonly CancellationToken _token;
    private readonly ProjectCalendarMath _taskCalendar;
    private readonly Entry[] _entries;
    private readonly Action<OfficeDiagnostic> _diagnostic;
    private readonly ProjectIntervalBudget _intervalBudget;
    private readonly bool _calculateCosts;
    private ProjectIntervalBudget.Scope? _intervalScope;
    private readonly long _preparedActualIntervals;
    private readonly decimal _requestedDuration;
    private readonly decimal _actualTaskDuration, _remainingTaskDuration;
    private sealed class Entry {
        internal ProjectAssignment Assignment = null!;
        internal ProjectCalendarMath Calendar = null!;
        internal ProjectCalendarMath RemainingCalendar = null!;
        internal ProjectResourceTimeline Resource = null!;
        internal decimal Units, Remaining, Actual, RemainingOvertime, ActualOvertime;
        internal DateTime? RemainingOrigin;
        internal Curve[] Curves = Array.Empty<Curve>();
        internal ProjectAssignmentInterval[] ActualIntervals = Array.Empty<ProjectAssignmentInterval>();
        internal bool FollowLabor;
        internal bool IndependentMaterialSpan;
        internal bool IsFixedMaterial => Assignment.Resource!.Type == ProjectResourceType.Material && Assignment.HasFixedRateUnits != false;
    }
    private readonly struct Curve {
        internal Curve(decimal from, decimal to, decimal work) { From = from; To = to; Work = work; }
        internal decimal From { get; }
        internal decimal To { get; }
        internal decimal Work { get; }
    }
    internal sealed class Result {
        internal DateTime Start, Finish;
        internal decimal Duration, ActualDuration, RemainingDuration;
        internal ProjectAssignmentSchedule[] Assignments = Array.Empty<ProjectAssignmentSchedule>();
    }
    internal ProjectTaskAllocation(ProjectTask task, ProjectAssignment[] assignments, ProjectScheduleOptions options,
        Func<IEnumerable<ProjectCalendar>, ProjectCalendarMath> calendar, Action<OfficeDiagnostic> diagnostic, CancellationToken token,
        ProjectIntervalBudget intervalBudget, IReadOnlyList<ProjectWorkingRange>? splits = null, bool calculateCosts = true) {
        _task = task; _document = task.Document; _options = options; _token = token; _diagnostic = diagnostic;
        _intervalBudget = intervalBudget;
        _calculateCosts = calculateCosts;
        using var preparation = _intervalBudget.Open(); _intervalScope = preparation;
        var projectCalendar = _document.Calendar ?? task.Calendar ?? throw new InvalidOperationException("Assignment calculation requires a project or task calendar.");
        _taskCalendar = calendar(new[] { task.Calendar ?? projectCalendar });
        _requestedDuration = task.Duration is ProjectDuration duration ? duration.Minutes(ProjectXmlValue.MinutesPerUnit(duration.Unit, duration.IsElapsed, _document))
            : task.IsManual == true && task.Start.HasValue && task.Finish.HasValue ? _taskCalendar.Between(task.Start.Value, task.Finish.Value) : 0m;
        if (task.Duration?.IsElapsed == true && assignments.Any(a => a.Resource?.Type != ProjectResourceType.Cost))
            throw new NotSupportedException("Elapsed tasks with work or material resources require an explicit working-time projection.");
        var work = assignments.Where(a => a.Resource?.Type == ProjectResourceType.Work).ToArray();
        bool redistribute = options.RedistributeEffortDrivenWork && (task.EffortDriven == true || task.Type == ProjectTaskType.FixedWork);
        decimal totalUnits = work.Sum(a => a.Units?.Value ?? a.Resource!.MaxUnits?.Value ?? 1m);
        decimal actual = ProjectWork.Sum(work.Select(a => a.ActualWork ?? default)).Minutes;
        decimal? remaining = task.RemainingWork?.Minutes ?? (task.Work.HasValue ? ProjectTimeUnits.SubtractMinutes(task.Work.Value.Minutes, actual) : (decimal?)null);
        if (redistribute && (!remaining.HasValue || remaining < 0 || totalUnits <= 0))
            throw new InvalidOperationException("Effort-driven redistribution requires nonnegative stored task work and positive assignment units.");
        _entries = assignments.Select(a => {
            token.ThrowIfCancellationRequested();
            if (a.Resource == null) throw new InvalidOperationException("Resolve every assignment resource before calculating work and costs.");
            var entry = new Entry { Assignment = a, Calendar = calendar(ProjectCalendarMath.AssignmentCalendars(a)), Resource = new ProjectResourceTimeline(a.Resource),
                Units = a.Units?.Value ?? a.Resource.MaxUnits?.Value ?? 1m };
            Prepare(entry, work.Length > 0, redistribute && a.Resource.Type == ProjectResourceType.Work ? ProjectTimeUnits.MultiplyDivideMinutes(remaining!.Value, entry.Units, totalUnits) : (decimal?)null);
            entry.RemainingCalendar = splits == null || splits.Count == 0 ? entry.Calendar : entry.Calendar.Excluding(splits);
            return entry;
        }).ToArray();
        _actualTaskDuration = task.ActualDuration is ProjectDuration recorded
            ? recorded.Minutes(ProjectXmlValue.MinutesPerUnit(recorded.Unit, recorded.IsElapsed, _document))
            : UnionMinutes(_entries.Where(e => e.Assignment.Resource!.Type == ProjectResourceType.Work).SelectMany(e => e.ActualIntervals));
        _remainingTaskDuration = task.RemainingDuration is ProjectDuration remainingDuration
            ? remainingDuration.Minutes(ProjectXmlValue.MinutesPerUnit(remainingDuration.Unit, remainingDuration.IsElapsed, _document))
            : _requestedDuration >= _actualTaskDuration ? ProjectTimeUnits.SubtractMinutes(_requestedDuration, _actualTaskDuration) : _requestedDuration - _actualTaskDuration;
        if (_remainingTaskDuration < 0 || Math.Abs(_requestedDuration - _actualTaskDuration - _remainingTaskDuration) > .001m)
            throw new InvalidDataException($"The duration of task UID {task.Uid} does not equal its actual plus remaining duration. Set matching progress values, or propose the new duration with {nameof(ProjectScheduleOptions)}.{nameof(ProjectScheduleOptions.TaskDurationOverrides)}.");
        foreach (var entry in _entries) PrepareCurves(entry, redistribute && entry.Assignment.Resource!.Type == ProjectResourceType.Work);
        if (options.TaskDurationOverrides != null && options.TaskDurationOverrides.TryGetValue(task.Uid, out var proposed)) {
            _requestedDuration = proposed.Minutes(ProjectXmlValue.MinutesPerUnit(proposed.Unit, false, _document));
            _remainingTaskDuration = ProjectTimeUnits.SubtractMinutes(_requestedDuration, _actualTaskDuration);
            ResizeRemainingAssignments();
        } else if (!HasActuals && _task.IsManual != true && _task.Type != ProjectTaskType.FixedDuration && _entries.Any(e =>
            e.Assignment.Resource!.Type == ProjectResourceType.Work && e.Curves.Length > 0)) {
            foreach (var entry in _entries) {
                var a = entry.Assignment;
                entry.FollowLabor = a.Resource!.Type == ProjectResourceType.Material &&
                    a.Work == null && a.RemainingWork == null && a.ActualWork == null &&
                    !a.Stop.HasValue && !a.Resume.HasValue && a.DelayMinutes.GetValueOrDefault() == 0 &&
                    (a.WorkContour ?? ProjectWorkContour.Flat) == ProjectWorkContour.Flat &&
                    a.TimephasedData.Count == 0;
            }
        }
        _preparedActualIntervals = _entries.Sum(e => (long)e.ActualIntervals.Length);
        preparation.Keep(_preparedActualIntervals); _intervalScope = null;
    }
    private void Warn(string code, string message, ProjectAssignment assignment) => _diagnostic(ProjectDiagnostics.Create(code,
        OfficeDiagnosticSeverity.Warning, message, "/Assignment[UID=" + assignment.Uid + "]"));
    private void Prepare(Entry entry, bool hasLabor, decimal? redistributed) {
        var assignment = entry.Assignment; var resource = assignment.Resource!;
        entry.Actual = assignment.ActualWork?.Minutes ?? 0m;
        if (assignment.PercentWorkComplete > 0 && entry.Actual <= 0)
            throw new InvalidDataException("Recorded assignment completion requires explicit actual work before calculation.");
        entry.ActualOvertime = assignment.ActualOvertimeWork?.Minutes ?? 0m;
        entry.RemainingOvertime = ProjectTimeUnits.SubtractMinutes(assignment.OvertimeWork?.Minutes ?? entry.ActualOvertime, entry.ActualOvertime);
        if (entry.ActualOvertime > entry.Actual || entry.RemainingOvertime < 0) throw new InvalidDataException("Overtime must be part of total work and actual overtime must be part of actual work.");
        if (resource.Type == ProjectResourceType.Cost) {
            if (assignment.Work?.Minutes > 0 || assignment.ActualWork?.Minutes > 0 || assignment.RemainingWork?.Minutes > 0
                || assignment.TimephasedData.Any(v => v.Type == ProjectTimephasedType.AssignmentRemainingWork || v.Type == ProjectTimephasedType.AssignmentActualWork || v.Type == ProjectTimephasedType.AssignmentActualOvertimeWork))
                throw new NotSupportedException("Cost resources accept entered monetary values; work quantities require an explicit work-resource projection.");
            return;
        }
        if (assignment.Work.HasValue && assignment.RemainingWork.HasValue
            && Math.Abs(assignment.Work.Value.Minutes - entry.Actual - assignment.RemainingWork.Value.Minutes) > .001m)
            throw new InvalidDataException("Assignment total work must equal actual plus remaining work.");
        decimal? stored = assignment.RemainingWork?.Minutes ?? (assignment.Work.HasValue ? ProjectTimeUnits.SubtractMinutes(assignment.Work.Value.Minutes, entry.Actual) : (decimal?)null);
        if (resource.Type == ProjectResourceType.Material) {
            decimal consumptionDuration = _requestedDuration;
            // Editing labor alone in Project retains the material assignment's own dated curve.
            if (hasLabor && stored > 0 && entry.Actual == 0 && assignment.Start is DateTime start &&
                assignment.Finish is DateTime finish && finish > start && assignment.DelayMinutes.GetValueOrDefault() == 0 &&
                (assignment.WorkContour ?? ProjectWorkContour.Flat) == ProjectWorkContour.Flat &&
                assignment.TimephasedData.Any(v => v.Type == ProjectTimephasedType.AssignmentRemainingWork)) {
                consumptionDuration = entry.Calendar.Between(start, finish);
                entry.IndependentMaterialSpan = true;
            }
            decimal quantity = assignment.HasFixedRateUnits == false ? VariableQuantity(assignment, entry.Units, consumptionDuration) : entry.Units;
            entry.Remaining = stored ?? ProjectTimeUnits.SubtractMinutes(quantity * 60m, entry.Actual);
            if (Math.Abs(entry.Actual + entry.Remaining - quantity * 60m) > .001m)
                throw new InvalidDataException("Material actual plus remaining consumption must equal the quantity declared by assignment units and rate scale.");
        } else entry.Remaining = redistributed ?? stored ?? ProjectTimeUnits.SubtractMinutes(ProjectTimeUnits.MultiplyDivideMinutes(_requestedDuration, entry.Units), entry.Actual);
        if (entry.Remaining < 0 || entry.RemainingOvertime > entry.Remaining) throw new InvalidDataException("Remaining work and overtime are inconsistent.");
        if (assignment.ActualFinish.HasValue && entry.Remaining > 0) throw new InvalidDataException("A completed assignment cannot have remaining work.");
        if (resource.Type == ProjectResourceType.Work && entry.Units <= 0 && entry.Remaining > entry.RemainingOvertime)
            throw new InvalidOperationException("Positive remaining regular work requires positive assignment units.");
        entry.ActualIntervals = ActualIntervals(entry);
    }
    private void PrepareCurves(Entry entry, bool redistributed) {
        var assignment = entry.Assignment; var resource = assignment.Resource!;
        if (resource.Type == ProjectResourceType.Cost) return;
        var storedCurves = assignment.TimephasedData.Where(v => v.Type == ProjectTimephasedType.AssignmentRemainingWork).OrderBy(v => v.Start).ToArray();
        if (storedCurves.Length != 0 && !redistributed) {
            entry.RemainingOrigin = storedCurves[0].Start ?? throw new InvalidDataException("Timephased work requires start and finish dates.");
            var curves = new List<Curve>(); DateTime? last = null;
            foreach (var item in storedCurves) {
                _token.ThrowIfCancellationRequested();
                RequireInterval(item); if (last > item.Start) throw new InvalidDataException("Remaining-work intervals overlap."); last = item.Finish;
                curves.Add(new Curve(entry.Calendar.Between(entry.RemainingOrigin.Value, item.Start!.Value),
                    entry.Calendar.Between(entry.RemainingOrigin.Value, item.Finish!.Value), WorkValue(item)));
            }
            decimal regular = ProjectTimeUnits.SubtractMinutes(entry.Remaining, entry.RemainingOvertime);
            if (Math.Abs(curves.Sum(c => c.Work) - regular) > 0.001m) throw new InvalidDataException("Timephased remaining regular work differs from the stored remaining work minus overtime.");
            if (entry.IndependentMaterialSpan &&
                (entry.RemainingOrigin != assignment.Start || last != assignment.Finish))
                throw new InvalidDataException("A material curve must span its stored assignment dates.");
            entry.Curves = curves.ToArray();
        } else {
            decimal regular = ProjectTimeUnits.SubtractMinutes(entry.Remaining, entry.RemainingOvertime);
            decimal duration = resource.Type == ProjectResourceType.Material ? _requestedDuration :
                _task.Type == ProjectTaskType.FixedDuration ? RemainingTaskDuration() : entry.Units > 0 ? ProjectTimeUnits.MultiplyDivideMinutes(regular, 1, entry.Units) : 0;
            if (_task.Type == ProjectTaskType.FixedDuration && resource.Type == ProjectResourceType.Work && duration > 0 && redistributed)
                entry.Units = ProjectWorkEquation.Units(ProjectWork.FromMinutes(regular), duration).Value;
            entry.Curves = entry.Remaining == 0 ? Array.Empty<Curve>() : entry.IsFixedMaterial && duration == 0
                ? new[] { new Curve(0, 0, regular) }
                : NamedCurves(assignment.WorkContour ?? ProjectWorkContour.Flat, duration, regular);
        }
    }
    private decimal RemainingTaskDuration() => _remainingTaskDuration;
    private decimal VariableQuantity(ProjectAssignment assignment, decimal units, decimal minutes) {
        var scale = assignment.MaterialRateScale ?? throw new InvalidOperationException("Variable material consumption requires an explicit rate scale.");
        decimal perUnit = ProjectTimeUnits.MaterialRateMinutes(scale, _document.Settings);
        return minutes / perUnit * units;
    }
    private static void RequireInterval(ProjectTimephasedValue value) {
        if (!value.Start.HasValue || !value.Finish.HasValue || value.Start > value.Finish || value.Value == null)
            throw new InvalidDataException("Timephased work requires an ordered range and a value.");
        ProjectCalendarMath.Local(value.Start.Value); ProjectCalendarMath.Local(value.Finish.Value);
    }
    private static decimal WorkValue(ProjectTimephasedValue value) {
        if (value.Value == null) throw new InvalidDataException("A work interval has no value.");
        return ProjectXmlValue.ParseWork(value.Value).Minutes;
    }
}
