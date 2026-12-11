namespace OfficeIMO.Project;

internal static partial class ProjectNativeSchedulingProfile {
    internal static bool HasZeroSlackDates(ProjectTask task) =>
        task.EarlyStart.HasValue && task.EarlyStart == task.LateStart &&
        task.EarlyFinish.HasValue && task.EarlyFinish == task.LateFinish &&
        task.Start == task.EarlyStart && task.Finish == task.EarlyFinish &&
        task.FreeSlackMinutes == 0 && task.IsCritical == true;

    // The producer stores a single summary for a flat assignment. Check all redundant
    // values against the model before exposing one compact remaining-work interval.
    internal static void ReadFlatAssignments(ProjectDocument document, ProjectNativeTable table,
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
            try {
                if (!HasQualifiedWorkMetadata(record) || record.Boolean(AssignmentContourFlag) != false ||
                    record.Value(RemainingWorkCurve) is not ProjectNativeValue curve ||
                    !IsFlatCurve(curve, work.Minutes / units, work.Minutes, units)) continue;
            } catch (Exception ex) when (ex is InvalidDataException or OverflowException) {
                // Optional records outside the bounded layout remain in the native source.
                continue;
            }

            if (++count > options.MaxTimephasedValues)
                throw new InvalidDataException("Project exceeds MaxTimephasedValues.");
            AddInterval(assignment, 1, start, finish, work);
            assignment.WorkContour = ProjectWorkContour.Flat;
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