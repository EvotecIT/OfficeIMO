namespace OfficeIMO.Project;

internal static partial class ProjectNativeSchedulingProfile {
    internal static bool TryEncodeProgress(ProjectAssignment assignment, CancellationToken token,
        out byte[] completed, out byte[] pending) {
        completed = pending = Array.Empty<byte>();
        if (assignment.Task is not ProjectTask task || assignment.Resource?.Type != ProjectResourceType.Work ||
            assignment.DelayMinutes > 0 || assignment.WorkContour is not (null or ProjectWorkContour.Flat) ||
            assignment.Units?.Value is not (1m or .5m) || assignment.Work is not ProjectWork work ||
            assignment.ActualWork is not ProjectWork actual || actual.Minutes <= 0 ||
            assignment.RemainingWork is not ProjectWork remaining || remaining.Minutes < 0 ||
            work.Minutes != actual.Minutes + remaining.Minutes ||
            assignment.PercentWorkComplete is not int percent || percent != task.PercentWorkComplete ||
            percent * work.Minutes != 100m * actual.Minutes ||
            assignment.Start is not DateTime start || assignment.Finish is not DateTime finish ||
            finish <= start || (finish.Date - start.Date).Days >= 366 || start != task.Start || finish != task.Finish ||
            assignment.ActualStart != start || task.ActualStart != start ||
            assignment.ActualFinish != (remaining.Minutes == 0 ? finish : (DateTime?)null) ||
            task.ActualFinish != assignment.ActualFinish || (assignment.OvertimeWork?.Minutes ?? 0m) != 0 ||
            (assignment.ActualOvertimeWork?.Minutes ?? 0m) != 0) return false;
        var resource = assignment.Resource.Calendar ?? assignment.Document.Calendar;
        if (resource == null) return false;
        decimal units = assignment.Units.Value.Value;
        try {
            var calendar = new ProjectCalendarMath(task.Calendar == null ? new[] { resource } : new[] { resource, task.Calendar }, 367, token);
            if (calendar.Snap(start, true) != start || calendar.Between(start, finish) * units != work.Minutes) return false;
            var stop = calendar.Add(start, actual.Minutes / units);
            var resume = remaining.Minutes == 0 ? stop : calendar.Snap(stop, true);
            if (stop != assignment.Stop || stop != task.Stop || resume != assignment.Resume || resume != task.Resume ||
                (remaining.Minutes == 0 ? stop != finish : calendar.Add(resume, remaining.Minutes / units) != finish)) return false;
            var cursor = start;
            int type = 2;
            foreach (var part in assignment.TimephasedData) {
                token.ThrowIfCancellationRequested();
                if (type == 2 && cursor == stop) { type = 1; cursor = resume; }
                if (part.Type != type || part.Uid != assignment.Uid || part.Unit is not (null or 1) ||
                    part.Start != cursor || part.Finish is not DateTime end || end <= cursor ||
                    end > (type == 2 ? stop : finish) || part.Value == null ||
                    ProjectXmlValue.ParseWork(part.Value).Minutes != calendar.Between(cursor, end) * units) return false;
                cursor = end;
            }
            if (cursor != finish) return false;
            completed = EncodeProgressCurve(actual.Minutes, units, true);
            pending = EncodeProgressCurve(remaining.Minutes, units, false);
            return IsFlatActual(new ProjectNativeValue(completed, 0, completed.Length), actual.Minutes, units) &&
                IsFlatRemainder(new ProjectNativeValue(pending, 0, pending.Length), remaining.Minutes, units);
        } catch (Exception ex) when (ex is InvalidDataException or FormatException or NotSupportedException or InvalidOperationException or OverflowException or ArgumentOutOfRangeException) {
            return false;
        }
    }

    private static byte[] EncodeProgressCurve(decimal minutes, decimal units, bool actual) {
        var bytes = new byte[actual ? 56 : minutes == 0 ? 72 : 100];
        using var buffer = new MemoryStream(bytes);
        using var writer = new BinaryWriter(buffer);
        uint span = checked((uint)(minutes / units * CurveClockUnitsPerMinute));
        double marker = minutes == 0 ? 0 : (double)units * (actual ? 10000 : FullUnitsMarker);
        double work = (double)(minutes * 1000m);
        writer.Write((ushort)(actual ? 1 : 0));
        writer.Write((ushort)(actual ? 24 : 32));
        writer.Write(actual ? 36 : CurveHeaderSize);
        writer.Write(marker);
        writer.Write(work);
        writer.Write(span);
        writer.Write(0);
        writer.Write(actual ? 0 : 1);
        if (!actual) writer.Write(0L);
        for (int i = 0; i < (actual ? 1 : 2) && minutes > 0; i++) {
            writer.Write(work);
            writer.Write(marker);
            if (!actual) writer.Write(0L);
            writer.Write(span);
        }
        return bytes;
    }
}
