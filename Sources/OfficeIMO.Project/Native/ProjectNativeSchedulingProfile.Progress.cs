namespace OfficeIMO.Project;

internal static partial class ProjectNativeSchedulingProfile {
    // MPP12 and MPP14 store actual work in a 56-byte record and the flat remainder
    // in a separate record. Require both and verify the split against working time.
    private static bool TryReadProgress(ProjectAssignment assignment, ProjectNativeRecord record,
        DateTime start, DateTime finish, decimal work, decimal units, CancellationToken token,
        out DateTime actualEnd, out DateTime? resume) {
        actualEnd = default;
        resume = null;
        var task = assignment.Task!;
        var calendars = ProjectCalendarMath.AssignmentCalendars(assignment);
        if (calendars.Length == 0 || (finish.Date - start.Date).Days >= 366 || units is not (1m or .5m) ||
            task.Start != start || task.Finish != finish || task.ActualStart != start ||
            assignment.ActualWork is not ProjectWork actual || assignment.RemainingWork is not ProjectWork remaining ||
            remaining.Minutes < 0 || actual.Minutes + remaining.Minutes != work ||
            task.PercentWorkComplete is not int percent || percent * work != 100m * actual.Minutes ||
            task.ActualFinish != (remaining.Minutes == 0 ? finish : (DateTime?)null) ||
            assignment.ActualStart.HasValue && assignment.ActualStart != start ||
            assignment.ActualFinish.HasValue && assignment.ActualFinish != task.ActualFinish ||
            assignment.PercentWorkComplete.HasValue && assignment.PercentWorkComplete != percent ||
            (assignment.OvertimeWork?.Minutes ?? 0) != 0 || (assignment.ActualOvertimeWork?.Minutes ?? 0) != 0) return false;
        try {
            if (IsNonDefault(record.Value(AssignmentDelay), 4) || IsNonDefault(record.Value(AssignmentLevelingDelay), 4) ||
                record.Boolean(AssignmentContourFlag) != false || record.Boolean(HasActualWorkCurve) != true ||
                record.Value(ActualWorkCurve) is not ProjectNativeValue completed ||
                record.Value(RemainingWorkCurve) is not ProjectNativeValue pending ||
                !IsFlatActual(completed, actual.Minutes, units)) return false;
            if (assignment.Document.NativeInfo!.Profile == ProjectNativeProfile.Mpp9
                ? !IsMpp9Remainder(pending, remaining.Minutes, true)
                : !IsFlatRemainder(pending, remaining.Minutes, units)) return false;
            var calendar = new ProjectCalendarMath(calendars, 367, token);
            if (calendar.Snap(start, true) != start || calendar.Between(start, finish) * units != work) return false;
            actualEnd = calendar.Add(start, actual.Minutes / units);
            if (assignment.Stop != actualEnd || task.Stop != actualEnd) return false;
            if (remaining.Minutes == 0) return actualEnd == finish && assignment.Resume == finish && task.Resume == finish;
            resume = calendar.Snap(actualEnd, true);
            return assignment.Resume == resume && task.Resume == resume && resume >= actualEnd && resume < finish && calendar.Add(resume.Value, remaining.Minutes / units) == finish;
        } catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or InvalidOperationException or OverflowException or ArgumentOutOfRangeException) {
            return false;
        }
    }

    // Project 2000 stores an opaque word at byte 36 and a 24-byte trailer.
    // The two records after progress repeat the same amount, rate and end offset.
    // Keep the unidentified bytes in the original file, never copy them to new curves.
    private static bool IsMpp9Remainder(ProjectNativeValue curve, decimal work, bool started) {
        if (work <= 0 || curve.Length != (started ? 124 : 68) || curve.UInt16() != 0 ||
            !HasCurveHeader(curve, work, work) || curve.UInt32(32) != 1 || curve.UInt32(40) != 0) return false;
        if (!started) return true;
        for (int i = CurveHeaderSize; i < 100; i += CurveSegmentSize) {
            if (curve.Double(i) != curve.Double(16) || curve.Double(i + 8) != FullUnitsMarker ||
                curve.UInt32(i + 16) != curve.UInt32(CurveHeaderSize + 16) || curve.UInt32(i + 20) != 0 ||
                curve.UInt32(i + 24) != curve.UInt32(24)) return false;
        }
        return true;
    }

    private static bool IsFlatActual(ProjectNativeValue curve, decimal work, decimal units) =>
        curve.Length == 56 && curve.UInt16(0) == 1 && curve.UInt16(2) == 24 && curve.UInt32(4) == 36 &&
        curve.Double(8) == (double)(units * 10000m) && curve.Double(16) == (double)(work * 1000m) &&
        curve.UInt32(24) == work / units * CurveClockUnitsPerMinute && curve.UInt32(28) == 0 && curve.UInt32(32) == 0 &&
        curve.Double(36) == curve.Double(16) && curve.Double(44) == curve.Double(8) && curve.UInt32(52) == curve.UInt32(24);

    private static bool IsFlatRemainder(ProjectNativeValue curve, decimal work, decimal units) {
        if (curve.Length != (work == 0 ? 72 : 100) || curve.UInt16(0) != 0 ||
            !HasCurveHeader(curve, work / units, work, units) || curve.UInt32(32) != 1 ||
            curve.UInt32(36) != 0 || curve.UInt32(40) != 0) return false;
        if (work == 0) return AreZeroWords(curve, CurveHeaderSize);
        for (int i = CurveHeaderSize; i < curve.Length; i += CurveSegmentSize)
            if (!CheckSegment(curve.Slice(i, CurveSegmentSize), work, FullUnitsMarker * (double)units) ||
                curve.UInt32(i + 24) != curve.UInt32(24)) return false;
        return true;
    }
}
