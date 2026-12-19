namespace OfficeIMO.Project;

internal static partial class ProjectNativeSchedulingProfile {
    // MPP12 and MPP14 store flat work as one summary, even when the schedule contains a
    // separate interval for every shift. A zero interval must be nonworking time.
    internal static bool TryEncodeRemainingWork(ProjectAssignment assignment, ProjectWork? remainingWork, ProjectNativeProfile profile,
        CancellationToken token, out byte[] bytes, out bool invalidDelay) {
        invalidDelay = false;
        bytes = Array.Empty<byte>();
        bool scalar = !assignment.TimephasedData.Any(t => t.Type is ProjectTimephasedType.AssignmentRemainingWork or ProjectTimephasedType.AssignmentActualWork);
        if (scalar && assignment.WorkContour is not (null or ProjectWorkContour.Flat)) return false;
        if (scalar && !IsAlignedAssignment(assignment)) return false;
        if (profile == ProjectNativeProfile.Mpp12 && assignment.Units?.Value is not (.5m or 1m)) return false;
        if (profile.HasExtendedRecords && (assignment.Task?.Start == null || assignment.Task.Finish == null ||
            assignment.Finish > assignment.Task.Finish)) return false;
        if (assignment.Task == null ||
            assignment.Resource?.Type != ProjectResourceType.Work || !IsUnstarted(assignment, scalar) ||
            assignment.Work is not ProjectWork total || total.Minutes <= 0 ||
            (!scalar || remainingWork.HasValue) && total.Minutes != remainingWork?.Minutes ||
            assignment.Units?.Value is not decimal units || units <= 0 || units > 1 ||
            assignment.Start is not DateTime start || assignment.Finish is not DateTime finish ||
            finish <= start || (finish.Date - start.Date).Days >= 366) return false;

        var calendars = ProjectCalendarMath.AssignmentCalendars(assignment);
        if (calendars.Length == 0) return false;
        try {
            var calendar = new ProjectCalendarMath(calendars, 367, token);
            var contour = assignment.WorkContour ?? ProjectWorkContour.Flat;
            if (assignment.Task.Start is DateTime taskStart) {
                decimal delay = assignment.DelayMinutes ?? 0m;
                if (delay > 0 && contour != ProjectWorkContour.Flat) return false;
                if (!MatchesWorkingDelay(calendar, taskStart, start, delay)) {
                    invalidDelay = true;
                    return false;
                }
            } else if (assignment.DelayMinutes > 0) return false;
            bool split = contour == ProjectWorkContour.Custom;
            bool named = !split && contour != ProjectWorkContour.Flat;
            if (split && (units is not (1m or .5m) || assignment.Task.Start != start || assignment.Task.Finish != finish))
                return false;
            if (named && (units is not (1m or .5m) || (int)contour is < 1 or > 6 ||
                assignment.Task.Start != start || assignment.Task.Finish != finish)) return false;
            var segments = named ? ContourSegments(contour, total.Minutes, units) : null;
            if (segments != null && segments[segments.Length - 1].Work != total.Minutes) return false;
            var runs = split ? new List<(decimal End, decimal Work, decimal Weight)>(7) : null;
            decimal cumulative = 0;
            int index = 0;
            decimal minutes = scalar ? calendar.Between(start, finish) : 0;
            DateTime cursor = scalar ? finish : start;
            foreach (var part in assignment.TimephasedData) {
                token.ThrowIfCancellationRequested();
                if (part.Type != ProjectTimephasedType.AssignmentRemainingWork) continue; // Caller has already validated and encoded all baseline intervals.
                if (part.Uid != assignment.Uid || part.Unit is not (null or ProjectTimephasedUnit.Hour) ||
                    part.Start is not DateTime from || from < cursor || part.Finish is not DateTime end || end <= from || end > finish ||
                    part.Value == null) return false;
                if (from != cursor) {
                    decimal gap = calendar.Between(cursor, from);
                    if (split && gap > 0) {
                        minutes += gap;
                        if (!AppendRun(runs!, minutes, cumulative, 0)) return false;
                    } else if (gap != 0) return false;
                }
                decimal working = calendar.Between(from, end);
                decimal fraction = units;
                if (segments != null && working > 0) {
                    if (index >= segments.Length || minutes + working > segments[index].End) return false;
                    fraction = segments[index].Weight;
                    if (minutes + working == segments[index].End) index++;
                }
                decimal amount = ProjectXmlValue.ParseWork(part.Value).Minutes;
                if (split && amount == 0) fraction = 0;
                if (amount != working * fraction) return false;
                if (split && working > 0) {
                    cumulative += amount;
                    if (!AppendRun(runs!, minutes + working, cumulative, fraction)) return false;
                }
                minutes += working;
                cursor = end;
            }
            if (runs != null) {
                if (runs.Count is not (3 or 5 or 7) || cumulative != total.Minutes) return false;
                segments = runs.ToArray();
                index = runs.Count;
            }
            decimal ticks = minutes * CurveClockUnitsPerMinute;
            if (cursor != finish || (segments == null ? minutes * units != total.Minutes : index != segments.Length) || ticks != decimal.Truncate(ticks) ||
                calendar.Snap(start, true) != start || calendar.Add(start, minutes) != finish ||
                (decimal)(double)(total.Minutes * 1000m) != total.Minutes * 1000m) return false;

            // Project 2000 has a 24-byte trailer. Leave its opaque producer bytes at zero.
            int flatSize = profile == ProjectNativeProfile.Mpp9 ? 68 : 72;
            using var stream = new MemoryStream(new byte[segments == null ? flatSize : CurveHeaderSize + segments.Length * CurveSegmentSize]);
            using var writer = new BinaryWriter(stream);
            writer.Write((ushort)(segments?.Length ?? 0));
            writer.Write((ushort)32);
            writer.Write(CurveHeaderSize);
            writer.Write(FullUnitsMarker * (double)units);
            writer.Write((double)(total.Minutes * 1000m));
            writer.Write(checked((uint)ticks));
            writer.Write(split ? 0 : (int)contour);
            if (segments == null) writer.Write(1);
            else {
                stream.Position = CurveHeaderSize;
                foreach (var segment in segments) {
                    decimal offset = segment.End * CurveClockUnitsPerMinute;
                    if (offset % 8 != 0 || (decimal)(double)(segment.Work * 1000m) != segment.Work * 1000m) return false;
                    writer.Write((double)(segment.Work * 1000m));
                    writer.Write(FullUnitsMarker * (double)segment.Weight);
                    writer.Write(0d);
                    writer.Write(checked((uint)offset));
                }
            }
            bytes = stream.ToArray();
            return true;
        } catch (Exception ex) when (ex is InvalidDataException or FormatException or NotSupportedException or InvalidOperationException or OverflowException) {
            // Keep the normal per-field loss findings when equivalence cannot be proved.
            return false;
        }
    }

    private static bool AppendRun(List<(decimal End, decimal Work, decimal Weight)> runs,
        decimal end, decimal work, decimal weight) {
        if (runs.Count == 0 && weight == 0) return false;
        if (runs.Count > 0 && runs[runs.Count - 1].Weight == weight) runs[runs.Count - 1] = (end, work, weight);
        else if (runs.Count < 7) runs.Add((end, work, weight));
        else return false;
        return true;
    }
}
