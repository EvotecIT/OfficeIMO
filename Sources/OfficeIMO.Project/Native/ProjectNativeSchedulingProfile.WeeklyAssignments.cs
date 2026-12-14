namespace OfficeIMO.Project;

internal static partial class ProjectNativeSchedulingProfile {
    private const int UnassignedResourceUid = -65535;
    private const int CurveHeaderSize = 44;
    private const int CurveSegmentSize = 28;
    private const decimal CurveClockUnitsPerMinute = 80m;
    private const double FullUnitsMarker = 160000;

    // This profile carries the exact producer assignment shape the weekly update can preserve.
    internal static bool ReadWeeklyAssignments(ProjectDocument document, ProjectNativeTable table, ProjectLoadOptions options, CancellationToken token) {
        if (table.Records.Count != 2 || document.Assignments.Count != 2 || document.Dependencies.Count != 1)
            return false;
        var link = document.Dependencies[0];
        if (link.Predecessor == null || link.CrossProject == true || link.Type != ProjectDependencyType.FinishToStart)
            return false;
        var work = document.Assignments.FirstOrDefault(a => a.Task == link.Predecessor && a.Resource?.Type == ProjectResourceType.Work);
        var placeholder = document.Assignments.FirstOrDefault(a => a.Task == link.Successor && IsWeeklyMilestonePlaceholder(a));
        if (work == null || placeholder == null || work.Units?.Value != 1m || !IsUnstarted(work)
            || work.Work is not ProjectWork total || total.Minutes <= 0 || total.Minutes != work.RemainingWork?.Minutes
            || work.Start is not DateTime start || work.Finish is not DateTime finish || finish <= start
            || work.Task!.Start != start || work.Task.Finish != finish || (finish.Date - start.Date).Days >= 366)
            return false;

        (ProjectWorkingRange Range, decimal Work)[] intervals;
        bool split;
        try {
            var placeholderRecord = table.Records.Single(r => r.Uid == placeholder.Uid);
            if (!HasQualifiedWorkMetadata(placeholderRecord) || placeholderRecord.Boolean(AssignmentContourFlag) != false
                || placeholderRecord.Value(RemainingWorkCurve) is not ProjectNativeValue emptyCurve || !IsFlatCurve(emptyCurve, 0, 0))
                return false;
            var record = table.Records.Single(r => r.Uid == work.Uid);
            if (!HasQualifiedWorkMetadata(record) || record.Value(RemainingWorkCurve) is not ProjectNativeValue curve)
                return false;
            var calendars = ProjectCalendarMath.AssignmentCalendars(work);
            if (calendars.Length == 0) return false;
            var calendar = new ProjectCalendarMath(calendars, 367, token);
            decimal span = calendar.Between(start, finish);
            if (span <= 0 || calendar.Snap(start, true) != start || calendar.Add(start, span) != finish)
                return false;
            split = record.Boolean(AssignmentContourFlag) == true;
            if (split) {
                if (curve.UInt16() != 3 || !TryReadSplitCurve(curve, calendar, start, span, total.Minutes, 1m, out intervals)) return false;
            } else {
                if (record.Boolean(AssignmentContourFlag) != false || span != total.Minutes || !IsFlatCurve(curve, span, total.Minutes))
                    return false;
                intervals = new[] { (new ProjectWorkingRange(start, finish), total.Minutes) };
            }
        } catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or InvalidOperationException or OverflowException) {
            return false;
        }
        if (intervals.Length > options.MaxTimephasedValues)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Project, "MaxTimephasedValues", options.MaxTimephasedValues, message: "Project exceeds MaxTimephasedValues.");
        foreach (var (range, minutes) in intervals) {
            var interval = work.TimephasedData.Add();
            interval.Type = ProjectTimephasedType.AssignmentRemainingWork;
            interval.Uid = work.Uid;
            interval.Start = range.Start;
            interval.Finish = range.Finish;
            interval.Value = ProjectXmlValue.Work(ProjectWork.FromMinutes(minutes));
        }
        work.WorkContour = split ? ProjectWorkContour.Custom : ProjectWorkContour.Flat;
        return true;
    }

    internal static bool IsWeeklyMilestonePlaceholder(ProjectAssignment assignment) =>
        assignment.Resource == null && assignment.SourceResourceUid == UnassignedResourceUid
        && assignment.Task is { IsMilestone: true } task && assignment.Start.HasValue && assignment.Start == assignment.Finish
        && assignment.Start == task.Start && assignment.Finish == task.Finish && IsUnstarted(assignment)
        && assignment.Work?.Minutes == 0 && assignment.RemainingWork?.Minutes == 0;

    private static bool IsUnstarted(ProjectAssignment assignment, bool allowMissingActual = false) =>
        (assignment.ActualWork?.Minutes == 0 || allowMissingActual && !assignment.ActualWork.HasValue) && !assignment.ActualStart.HasValue && !assignment.ActualFinish.HasValue
        && assignment.PercentWorkComplete is null or 0 && (assignment.OvertimeWork?.Minutes ?? 0m) == 0
        && (assignment.ActualOvertimeWork?.Minutes ?? 0m) == 0;

    private static bool HasQualifiedWorkMetadata(ProjectNativeRecord assignment, bool allowWorkingDelay = false) =>
        (allowWorkingDelay || !IsNonDefault(assignment.Value(AssignmentDelay), 4)) && !IsNonDefault(assignment.Value(AssignmentLevelingDelay), 4)
        && assignment.Boolean(HasActualWorkCurve) != true && !assignment.Value(ActualWorkCurve).HasValue;

    private static bool IsFlatCurve(ProjectNativeValue curve, decimal span, decimal work, decimal units = 1m) =>
        IsDefaultRemainingWorkRecord(curve) && HasCurveHeader(curve, span, work, units)
        && curve.UInt32(32) == (work > 0 ? 1u : 0u) && AreZeroWords(curve, 36);

    private static bool HasCurveHeader(ProjectNativeValue curve, decimal span, decimal work, decimal units = 1m, uint contour = 0) =>
        curve.UInt16(2) == 32 && curve.UInt32(4) == CurveHeaderSize
        && curve.Double(8) == (work > 0 ? FullUnitsMarker * (double)units : 0) && curve.Double(16) == (double)(work * 1000m)
        && curve.UInt32(24) == span * CurveClockUnitsPerMinute && curve.UInt32(28) == contour;

    // Work and pauses alternate. Segment offsets count working time, so a
    // weekend inside a pause consumes no additional working minutes.
    private static bool TryReadSplitCurve(ProjectNativeValue curve, ProjectCalendarMath calendar, DateTime start, decimal span,
        decimal work, decimal units, out (ProjectWorkingRange Range, decimal Work)[] intervals) {
        intervals = Array.Empty<(ProjectWorkingRange, decimal)>();
        if (curve.Length < CurveHeaderSize || curve.UInt16() is not (3 or 5 or 7) ||
            curve.Length != CurveHeaderSize + curve.UInt16() * CurveSegmentSize ||
            !HasCurveHeader(curve, span, work, units) || curve.UInt32(32) != 0 || curve.UInt32(36) != 0 || curve.UInt32(40) != 0)
            return false;

        intervals = new (ProjectWorkingRange, decimal)[(curve.UInt16() + 1) / 2];
        decimal previous = 0, cumulative = 0;
        for (int i = 0; i < curve.UInt16(); i++) {
            var segment = curve.Slice(CurveHeaderSize + i * CurveSegmentSize, CurveSegmentSize);
            uint ticks = segment.UInt32(24);
            decimal end = ticks / CurveClockUnitsPerMinute;
            if (ticks % 8 != 0 || end <= previous || end > span) return false;
            bool working = i % 2 == 0;
            if (working) {
                decimal amount = (end - previous) * units;
                cumulative += amount;
                var from = previous == 0 ? start : calendar.Snap(calendar.Add(start, previous), true);
                intervals[i / 2] = (new ProjectWorkingRange(from, calendar.Add(start, end)), amount);
            }
            if (!CheckSegment(segment, cumulative, working ? FullUnitsMarker * (double)units : 0)) return false;
            previous = end;
        }
        return previous == span && cumulative == work;
    }

    private static bool CheckSegment(ProjectNativeValue segment, decimal cumulativeWork, double unitsMarker) =>
        segment.Double() == (double)(cumulativeWork * 1000m) && segment.Double(8) == unitsMarker && segment.Double(16) == 0;

    private static bool AreZeroWords(ProjectNativeValue value, int offset) {
        for (; offset < value.Length; offset += sizeof(uint)) if (value.UInt32(offset) != 0) return false;
        return true;
    }

}
