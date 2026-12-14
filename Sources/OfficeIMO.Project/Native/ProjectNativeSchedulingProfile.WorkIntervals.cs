namespace OfficeIMO.Project;

internal static partial class ProjectNativeSchedulingProfile {
    // MPP12 and MPP14 store free slack and both date pairs, without a separate total slack scalar.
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
        if (task.IsSummary || task.IsManual == true || task.Deadline != null ||
            task.Duration?.IsElapsed != false || task.FreeSlackMinutes is not decimal free || free <= 0 ||
            lateStart <= start || lateFinish <= finish || lateStart - start > TimeSpan.FromDays(31) ||
            lateFinish - finish > TimeSpan.FromDays(31) || (task.Calendar ?? task.Document.Calendar) is not ProjectCalendar calendar ||
            calendar.BaseCalendar != null ||
            calendar.WorkWeeks.Count != 0 || calendar.Exceptions.Count != 0) return null;
        try {
            int days = task.Document.Settings.CriticalSlackLimitDays ?? 0;
            if (!SupportsCriticalLimit(days) ||
                task.IsCritical != (free <= days * ProjectTimeUnits.MinutesPerUnit(ProjectDurationUnit.Day, false, task.Document.Settings)))
                return null;
            var math = new ProjectCalendarMath(new[] { calendar }, 33, token);
            return math.Between(start, lateStart) == free && math.Between(finish, lateFinish) == free ? free : null;
        } catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or OverflowException) {
            return null;
        }
    }

    private static bool MatchesWorkingDelay(ProjectCalendarMath calendar, DateTime taskStart, DateTime start, decimal delay) =>
        delay >= 0 && delay <= 366m * 1440m && calendar.Snap(calendar.Add(taskStart, delay), true) == start;

    private static bool IsAlignedAssignment(ProjectAssignment assignment) =>
        assignment.Units?.Value is .5m or 1m &&
        assignment.DelayMinutes is null or 0 &&
        assignment.Start is DateTime start && assignment.Finish is DateTime finish &&
        assignment.Task?.Start == start && assignment.Task.Finish == finish && (finish.Date - start.Date).Days < 366;

    // The producer stores a single summary for a flat assignment. Check all redundant
    // values against the model before exposing one compact remaining-work interval.
    internal static void ReadWorkIntervals(ProjectDocument document, ProjectNativeTable table,
        ProjectLoadOptions options, CancellationToken token) {
        bool project2007 = document.NativeInfo!.Profile == ProjectNativeProfile.Mpp12;
        bool legacy = document.NativeInfo.Profile == ProjectNativeProfile.Mpp9;
        int count = 0;
        foreach (var record in table.Records) {
            token.ThrowIfCancellationRequested();
            if (!document.AssignmentIndex.TryGetValue(record.Uid, out var assignment) ||
                assignment.Resource?.Type != ProjectResourceType.Work || assignment.Task == null ||
                assignment.Units?.Value is not decimal units || units <= 0 || units > 1 ||
                assignment.Work is not ProjectWork work || work.Minutes <= 0 ||
                assignment.Start is not DateTime start || assignment.Finish is not DateTime finish || finish <= start)
                continue;

            if (legacy && (units != 1m || assignment.Task.Start != start || assignment.Task.Finish != finish ||
                (finish.Date - start.Date).Days >= 366 || assignment.DelayMinutes > 0)) continue;
            if (assignment.ActualWork?.Minutes > 0) {
                if (!TryReadProgress(assignment, record, start, finish, work.Minutes, units, token, out var end, out var resume)) continue;
                int needed = resume.HasValue ? 2 : 1;
                if (options.MaxTimephasedValues - count < needed)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Project, "MaxTimephasedValues", options.MaxTimephasedValues, message: "Project exceeds MaxTimephasedValues.");
                count += needed;
                AddInterval(assignment, ProjectTimephasedType.AssignmentActualWork, start, end, assignment.ActualWork.Value);
                if (resume.HasValue) AddInterval(assignment, ProjectTimephasedType.AssignmentRemainingWork, resume.Value, finish, assignment.RemainingWork!.Value);
                assignment.ActualStart = start;
                if (!resume.HasValue) assignment.ActualFinish = end;
                assignment.PercentWorkComplete = assignment.Task.PercentWorkComplete;
                assignment.WorkContour = ProjectWorkContour.Flat;
                continue;
            }

            if (!IsUnstarted(assignment, allowMissingActual: document.NativeSource!.CreatedByOfficeIMO) || assignment.RemainingWork?.Minutes != work.Minutes ||
                project2007 && units is not (1m or .5m)) continue;
            (ProjectWorkingRange Range, decimal Work)[]? intervals;
            ProjectWorkContour contour;
            try {
                if (!HasQualifiedWorkMetadata(record, allowWorkingDelay: assignment.DelayMinutes > 0) || record.Boolean(AssignmentContourFlag) is not bool split ||
                    record.Value(RemainingWorkCurve) is not ProjectNativeValue curve) continue;
                if (split && (legacy || assignment.DelayMinutes > 0)) continue;
                if (split) {
                    var calendar = CurveCalendar(assignment, start, finish, token);
                    if (calendar == null || units is not (1m or .5m) ||
                        !TryReadSplitCurve(curve, calendar, start, calendar.Between(start, finish), work.Minutes, units, out intervals) ||
                        intervals[intervals.Length - 1].Range.Finish != finish) continue;
                    contour = ProjectWorkContour.Custom;
                } else if (legacy ? IsMpp9Remainder(curve, work.Minutes, false) : IsFlatCurve(curve, work.Minutes / units, work.Minutes, units)) {
                    if (legacy) {
                        var calendar = CurveCalendar(assignment, start, finish, token);
                        if (calendar == null || calendar.Add(start, work.Minutes / units) != finish) continue;
                    }
                    else {
                        if (assignment.Task.Start is not DateTime taskStart || assignment.Task.Finish is not DateTime taskFinish ||
                            finish > taskFinish || (finish.Date - start.Date).Days >= 366) continue;
                        var calendars = ProjectCalendarMath.AssignmentCalendars(assignment);
                        if (calendars.Length == 0) continue;
                        var calendar = new ProjectCalendarMath(calendars, 367, token);
                        if (!MatchesWorkingDelay(calendar, taskStart, start, assignment.DelayMinutes ?? 0m) ||
                            calendar.Add(start, work.Minutes / units) != finish) continue;
                    }
                    contour = ProjectWorkContour.Flat;
                    intervals = null;
                } else if (legacy || units is not (1m or .5m) || assignment.DelayMinutes > 0 || !TryReadNamedContour(assignment, curve, start, finish, work.Minutes, units, token,
                    out contour, out intervals)) continue;
            } catch (Exception ex) when (ex is InvalidDataException or OverflowException or InvalidOperationException or NotSupportedException or ArgumentException) {
                // Optional records outside the bounded layout remain in the native source.
                continue;
            }

            if ((intervals?.Length ?? 1) > options.MaxTimephasedValues - count)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Project, "MaxTimephasedValues", options.MaxTimephasedValues, message: "Project exceeds MaxTimephasedValues.");
            count += intervals?.Length ?? 1;
            if (intervals == null) {
                AddInterval(assignment, ProjectTimephasedType.AssignmentRemainingWork, start, finish, work);
            } else {
                foreach (var interval in intervals)
                    AddInterval(assignment, ProjectTimephasedType.AssignmentRemainingWork, interval.Range.Start, interval.Range.Finish, new ProjectWork(interval.Work));
            }
            assignment.WorkContour = contour;
            if (document.NativeSource!.CreatedByOfficeIMO) assignment.PercentWorkComplete ??= 0;
        }
    }
    private static void AddInterval(ProjectAssignment assignment, ProjectTimephasedType kind, DateTime start, DateTime end, ProjectWork work) {
        var interval = assignment.TimephasedData.Add();
        interval.Type = kind;
        interval.Uid = assignment.Uid;
        interval.Start = start;
        interval.Finish = end;
        interval.Value = ProjectXmlValue.Work(work);
    }
}