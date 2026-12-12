namespace OfficeIMO.Project;

internal static partial class ProjectNativeSchedulingProfile {
    // MPP14 stores flat work as one summary, even when the schedule contains a
    // separate interval for every shift. A zero interval must be nonworking time.
    internal static bool TryEncodeFlatWork(ProjectAssignment assignment, CancellationToken token, out byte[] bytes) {
        bytes = Array.Empty<byte>();
        if (assignment.TimephasedData.Count == 0 || assignment.Task == null ||
            assignment.Resource?.Type != ProjectResourceType.Work || !IsUnstarted(assignment) ||
            assignment.WorkContour is not (null or ProjectWorkContour.Flat) ||
            assignment.Work is not ProjectWork total || total.Minutes <= 0 ||
            total.Minutes != assignment.RemainingWork?.Minutes ||
            assignment.Units?.Value is not decimal units || units <= 0 || units > 1 ||
            assignment.Start is not DateTime start || assignment.Finish is not DateTime finish ||
            finish <= start || (finish.Date - start.Date).Days >= 366) return false;

        var resource = assignment.Resource.Calendar ?? assignment.Document.Calendar;
        if (resource == null) return false;
        try {
            var calendar = new ProjectCalendarMath(assignment.Task.Calendar == null ? new[] { resource }
                : new[] { resource, assignment.Task.Calendar }, 367, token);
            decimal minutes = 0;
            DateTime cursor = start;
            foreach (var part in assignment.TimephasedData) {
                token.ThrowIfCancellationRequested();
                if (part.Type != 1) continue; // Caller has already validated and encoded all baseline intervals.
                if (part.Uid != assignment.Uid || part.Unit is not (null or 1) ||
                    part.Start != cursor || part.Finish is not DateTime end || end <= cursor || end > finish ||
                    part.Value == null) return false;
                decimal working = calendar.Between(cursor, end);
                if (ProjectXmlValue.ParseWork(part.Value).Minutes != working * units) return false;
                minutes += working;
                cursor = end;
            }
            decimal ticks = minutes * CurveClockUnitsPerMinute;
            if (cursor != finish || minutes * units != total.Minutes || ticks != decimal.Truncate(ticks) ||
                calendar.Snap(start, true) != start || calendar.Add(start, minutes) != finish ||
                (decimal)(double)(total.Minutes * 1000m) != total.Minutes * 1000m) return false;

            using var stream = new MemoryStream(new byte[72]);
            using var writer = new BinaryWriter(stream);
            writer.Write((ushort)0);
            writer.Write((ushort)32);
            writer.Write(CurveHeaderSize);
            writer.Write(FullUnitsMarker * (double)units);
            writer.Write((double)(total.Minutes * 1000m));
            writer.Write(checked((uint)ticks));
            writer.Write(0);
            writer.Write(1);
            bytes = stream.ToArray();
            return true;
        } catch (Exception ex) when (ex is InvalidDataException or FormatException or NotSupportedException or InvalidOperationException or OverflowException) {
            // Keep the normal per-field loss findings when equivalence cannot be proved.
            return false;
        }
    }
}
