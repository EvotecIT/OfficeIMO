namespace OfficeIMO.Project;

internal static partial class ProjectNativeSchedulingProfile {
    private static (decimal End, decimal Work, decimal Weight)[] ContourSegments(ProjectWorkContour contour, decimal work) {
        var weights = ProjectTaskAllocation.ContourWeights(contour);
        decimal step = work / weights.Sum();
        decimal cumulative = 0;
        var segments = new List<(decimal, decimal, decimal)>(weights.Length);
        for (int i = 0; i < weights.Length;) {
            decimal weight = weights[i];
            int first = i++;
            while (i < weights.Length && weights[i] == weight) i++;
            cumulative += (i - first) * step * weight;
            segments.Add((i * step, cumulative, weight));
        }
        return segments.ToArray();
    }

    private static ProjectCalendarMath? CurveCalendar(ProjectAssignment assignment, DateTime start, DateTime finish, CancellationToken token) {
        if ((finish.Date - start.Date).Days >= 366 || assignment.Task!.Start != start || assignment.Task.Finish != finish)
            return null;
        var resource = assignment.Resource!.Calendar ?? assignment.Document.Calendar;
        if (resource == null) return null;
        var calendar = new ProjectCalendarMath(assignment.Task.Calendar == null ? new[] { resource }
            : new[] { resource, assignment.Task.Calendar }, 367, token);
        return calendar.Snap(start, true) == start ? calendar : null;
    }

    // MPP14 merges adjacent tenths with equal allocation. Check every cumulative
    // value and clock boundary before exposing any of the compact periods.
    private static bool TryReadNamedContour(ProjectAssignment assignment, ProjectNativeValue curve,
        DateTime start, DateTime finish, decimal work, CancellationToken token, out ProjectWorkContour contour,
        out (ProjectWorkingRange Range, decimal Work)[] intervals) {
        contour = default;
        intervals = Array.Empty<(ProjectWorkingRange, decimal)>();
        if (curve.Length < CurveHeaderSize || curve.UInt32(28) is < 1 or > 6 ||
            curve.UInt16() is < 1 or > 10 || curve.Length != CurveHeaderSize + curve.UInt16() * CurveSegmentSize ||
            curve.UInt32(32) != 0 || curve.UInt32(36) != 0 || curve.UInt32(40) != 0)
            return false;
        contour = (ProjectWorkContour)curve.UInt32(28);
        var segments = ContourSegments(contour, work);
        if (segments.Length != curve.UInt16() || segments[segments.Length - 1].Work != work) return false;
        decimal span = segments[segments.Length - 1].End;
        if (!HasCurveHeader(curve, span, work, contour: (uint)contour)) return false;
        var calendar = CurveCalendar(assignment, start, finish, token);
        if (calendar == null || calendar.Between(start, finish) != span) return false;
        intervals = new (ProjectWorkingRange, decimal)[curve.UInt16()];
        decimal previous = 0, cumulative = 0;
        var from = start;
        for (int index = 0; index < segments.Length; index++) {
            token.ThrowIfCancellationRequested();
            var expected = segments[index];
            var segment = curve.Slice(CurveHeaderSize + index * CurveSegmentSize, CurveSegmentSize);
            if (segment.UInt32(24) % 8 != 0 || segment.UInt32(24) != expected.End * CurveClockUnitsPerMinute ||
                !CheckSegment(segment, expected.Work, FullUnitsMarker * (double)expected.Weight)) return false;
            var end = calendar.Add(from, expected.End - previous);
            intervals[index] = (new ProjectWorkingRange(from, end), expected.Work - cumulative);
            if (index + 1 == segments.Length) return end == finish;
            from = calendar.Snap(end, true);
            previous = expected.End;
            cumulative = expected.Work;
        }
        return false;
    }
}
