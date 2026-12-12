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
            var resourceCalendar = work.Resource!.Calendar ?? document.Calendar;
            if (resourceCalendar == null) return false;
            var calendar = new ProjectCalendarMath(work.Task.Calendar == null ? new[] { resourceCalendar }
                : new[] { resourceCalendar, work.Task.Calendar }, 367, token);
            decimal span = calendar.Between(start, finish);
            if (span <= 0 || calendar.Snap(start, true) != start || calendar.Add(start, span) != finish)
                return false;
            split = record.Boolean(AssignmentContourFlag) == true;
            if (split) {
                if (!TryReadSplitCurve(curve, calendar, start, span, total.Minutes, out intervals)) return false;
            } else {
                if (record.Boolean(AssignmentContourFlag) != false || span != total.Minutes || !IsFlatCurve(curve, span, total.Minutes))
                    return false;
                intervals = new[] { (new ProjectWorkingRange(start, finish), total.Minutes) };
            }
        } catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or InvalidOperationException or OverflowException) {
            return false;
        }
        if (intervals.Length > options.MaxTimephasedValues)
            throw new InvalidDataException("Project exceeds MaxTimephasedValues.");
        foreach (var (range, minutes) in intervals) {
            var interval = work.TimephasedData.Add();
            interval.Type = 1;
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

    private static bool IsUnstarted(ProjectAssignment assignment) =>
        assignment.ActualWork?.Minutes == 0 && !assignment.ActualStart.HasValue && !assignment.ActualFinish.HasValue
        && assignment.PercentWorkComplete is null or 0 && (assignment.OvertimeWork?.Minutes ?? 0m) == 0
        && (assignment.ActualOvertimeWork?.Minutes ?? 0m) == 0;

    private static bool HasQualifiedWorkMetadata(ProjectNativeRecord assignment) =>
        !IsNonDefault(assignment.Value(AssignmentDelay), 4) && !IsNonDefault(assignment.Value(AssignmentLevelingDelay), 4)
        && assignment.Boolean(HasActualWorkCurve) != true && !assignment.Value(ActualWorkCurve).HasValue;

    private static bool IsFlatCurve(ProjectNativeValue curve, decimal span, decimal work, decimal units = 1m) =>
        IsDefaultRemainingWorkRecord(curve) && HasCurveHeader(curve, span, work, units)
        && curve.UInt32(32) == (work > 0 ? 1u : 0u) && AreZeroWords(curve, 36);

    private static bool HasCurveHeader(ProjectNativeValue curve, decimal span, decimal work, decimal units = 1m, uint contour = 0) =>
        curve.UInt16(2) == 32 && curve.UInt32(4) == CurveHeaderSize
        && curve.Double(8) == (work > 0 ? FullUnitsMarker * (double)units : 0) && curve.Double(16) == (double)(work * 1000m)
        && curve.UInt32(24) == span * CurveClockUnitsPerMinute && curve.UInt32(28) == contour;

    // Three 28-byte entries represent work, an interruption, then work. Each stores
    // cumulative work and an end offset measured in working time on the assignment calendar.
    private static bool TryReadSplitCurve(ProjectNativeValue curve, ProjectCalendarMath calendar, DateTime start, decimal span,
        decimal work, out (ProjectWorkingRange Range, decimal Work)[] intervals) {
        intervals = Array.Empty<(ProjectWorkingRange, decimal)>();
        const int segmentCount = 3;
        if (curve.Length != CurveHeaderSize + segmentCount * CurveSegmentSize || curve.UInt16() != segmentCount
            || !HasCurveHeader(curve, span, work) || curve.UInt32(32) != 0 || curve.UInt32(36) != 0 || curve.UInt32(40) != 0)
            return false;

        var first = curve.Slice(CurveHeaderSize, CurveSegmentSize);
        var gap = curve.Slice(CurveHeaderSize + CurveSegmentSize, CurveSegmentSize);
        var last = curve.Slice(CurveHeaderSize + 2 * CurveSegmentSize, CurveSegmentSize);
        uint firstEndOffset = first.UInt32(24), gapEndOffset = gap.UInt32(24), lastEndOffset = last.UInt32(24);
        if (firstEndOffset == 0 || firstEndOffset >= gapEndOffset || gapEndOffset >= lastEndOffset
            || firstEndOffset % 8 != 0 || gapEndOffset % 8 != 0 || lastEndOffset != curve.UInt32(24))
            return false;

        decimal firstEnd = firstEndOffset / CurveClockUnitsPerMinute;
        decimal gapEnd = gapEndOffset / CurveClockUnitsPerMinute;
        if (work != firstEnd + span - gapEnd || !CheckSegment(first, firstEnd, FullUnitsMarker)
            || !CheckSegment(gap, firstEnd, 0) || !CheckSegment(last, work, FullUnitsMarker))
            return false;
        intervals = new[] {
            (new ProjectWorkingRange(start, calendar.Add(start, firstEnd)), firstEnd),
            (new ProjectWorkingRange(calendar.Snap(calendar.Add(start, gapEnd), true), calendar.Add(start, span)), span - gapEnd)
        };
        return true;
    }

    private static bool CheckSegment(ProjectNativeValue segment, decimal cumulativeWork, double unitsMarker) =>
        segment.Double() == (double)(cumulativeWork * 1000m) && segment.Double(8) == unitsMarker && segment.Double(16) == 0;

    private static bool AreZeroWords(ProjectNativeValue value, int offset) {
        for (; offset < value.Length; offset += sizeof(uint)) if (value.UInt32(offset) != 0) return false;
        return true;
    }

}
