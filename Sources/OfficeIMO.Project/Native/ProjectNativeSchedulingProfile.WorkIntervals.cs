namespace OfficeIMO.Project;

internal static partial class ProjectNativeSchedulingProfile {
    // MPP14 stores free slack and both date pairs, without a separate total slack scalar.
    internal static decimal? DerivedTotalSlack(ProjectTask task, CancellationToken token) {
        if (task.EarlyStart is not DateTime start || task.EarlyFinish is not DateTime finish ||
            task.LateStart is not DateTime lateStart || task.LateFinish is not DateTime lateFinish ||
            task.Start is not DateTime actual || task.Finish != finish) return null;
        if (actual != start) {
            // The producer stores early start before leveling. Require the exact delay,
            // without any inferred movement across a nonworking interval.
            if (task.IsSummary || task.IsManual == true || actual < start ||
                task.LevelingDelay is not { IsElapsed: true, IsEstimated: false } delay ||
                delay.Minutes(ProjectXmlValue.MinutesPerUnit(delay.Unit, true, task.Document)) !=
                    (actual - start).Ticks / (decimal)TimeSpan.TicksPerMinute) return null;
            start = actual;
        }
        if (start == lateStart && finish == lateFinish && task.FreeSlackMinutes == 0 && task.IsCritical == true) return 0;
        if (task.IsSummary || task.IsManual == true || task.IsCritical != false || task.Deadline != null ||
            task.Duration?.IsElapsed != false || task.FreeSlackMinutes is not decimal free || free <= 0 ||
            lateStart <= start || lateFinish <= finish || lateStart - start > TimeSpan.FromDays(31) ||
            lateFinish - finish > TimeSpan.FromDays(31) || task.Document.Calendar is not ProjectCalendar calendar ||
            task.Calendar != null && task.Calendar != calendar || calendar.BaseCalendar != null ||
            calendar.WorkWeeks.Count != 0 || calendar.Exceptions.Count != 0) return null;
        try {
            var math = new ProjectCalendarMath(new[] { calendar }, 33, token);
            return math.Between(start, lateStart) == free && math.Between(finish, lateFinish) == free ? free : null;
        } catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or OverflowException) {
            return null;
        }
    }

    // The producer stores a single summary for a flat assignment. Check all redundant
    // values against the model before exposing one compact remaining-work interval.
    internal static void ReadWorkIntervals(ProjectDocument document, ProjectNativeTable table,
        ProjectLoadOptions options, CancellationToken token) {
        int count = 0;
        foreach (var record in table.Records) {
            token.ThrowIfCancellationRequested();
            if (!document.AssignmentIndex.TryGetValue(record.Uid, out var assignment) ||
                assignment.Resource?.Type != ProjectResourceType.Work || assignment.Task == null ||
                assignment.Units?.Value is not decimal units || units <= 0 || units > 1 ||
                assignment.Work is not ProjectWork work || work.Minutes <= 0 ||
                assignment.Start is not DateTime start || assignment.Finish is not DateTime finish || finish <= start)
                continue;

            if (assignment.ActualWork?.Minutes > 0) {
                if (!TryReadProgress(assignment, record, start, finish, work.Minutes, units, token, out var end, out var resume)) continue;
                int needed = resume.HasValue ? 2 : 1;
                if (options.MaxTimephasedValues - count < needed)
                    throw new InvalidDataException("Project exceeds MaxTimephasedValues.");
                count += needed;
                AddInterval(assignment, 2, start, end, assignment.ActualWork.Value);
                if (resume.HasValue) AddInterval(assignment, 1, resume.Value, finish, assignment.RemainingWork!.Value);
                assignment.ActualStart = start;
                if (!resume.HasValue) assignment.ActualFinish = end;
                assignment.PercentWorkComplete = assignment.Task.PercentWorkComplete;
                assignment.WorkContour = ProjectWorkContour.Flat;
                continue;
            }

            if (!IsUnstarted(assignment) || assignment.RemainingWork?.Minutes != work.Minutes) continue;
            (ProjectWorkingRange Range, decimal Work)[]? intervals;
            ProjectWorkContour contour;
            try {
                if (!HasQualifiedWorkMetadata(record, allowWorkingDelay: assignment.DelayMinutes > 0) || record.Boolean(AssignmentContourFlag) is not bool split ||
                    record.Value(RemainingWorkCurve) is not ProjectNativeValue curve) continue;
                if (assignment.DelayMinutes > 0 && split) continue;
                if (split) {
                    var calendar = CurveCalendar(assignment, start, finish, token);
                    if (calendar == null || units is not (1m or .5m) ||
                        !TryReadSplitCurve(curve, calendar, start, calendar.Between(start, finish), work.Minutes, units, out intervals) ||
                        intervals[intervals.Length - 1].Range.Finish != finish) continue;
                    contour = ProjectWorkContour.Custom;
                } else if (IsFlatCurve(curve, work.Minutes / units, work.Minutes, units)) {
                    contour = ProjectWorkContour.Flat;
                    intervals = null;
                } else if (units != 1m || assignment.DelayMinutes > 0 || !TryReadNamedContour(assignment, curve, start, finish, work.Minutes, token,
                    out contour, out intervals)) continue;
            } catch (Exception ex) when (ex is InvalidDataException or OverflowException or InvalidOperationException or NotSupportedException or ArgumentException) {
                // Optional records outside the bounded layout remain in the native source.
                continue;
            }

            if ((intervals?.Length ?? 1) > options.MaxTimephasedValues - count)
                throw new InvalidDataException("Project exceeds MaxTimephasedValues.");
            count += intervals?.Length ?? 1;
            if (intervals == null) {
                AddInterval(assignment, 1, start, finish, work);
            } else {
                foreach (var interval in intervals)
                    AddInterval(assignment, 1, interval.Range.Start, interval.Range.Finish, new ProjectWork(interval.Work));
            }
            assignment.WorkContour = contour;
            if (document.NativeSource!.CreatedByOfficeIMO) assignment.PercentWorkComplete ??= 0;
        }
    }
    private static void AddInterval(ProjectAssignment assignment, int kind, DateTime start, DateTime end, ProjectWork work) {
        var interval = assignment.TimephasedData.Add();
        interval.Type = kind;
        interval.Uid = assignment.Uid;
        interval.Start = start;
        interval.Finish = end;
        interval.Value = ProjectXmlValue.Work(work);
    }
}