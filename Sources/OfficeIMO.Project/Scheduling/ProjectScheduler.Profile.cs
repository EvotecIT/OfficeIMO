using System.Xml.Linq;

namespace OfficeIMO.Project;

internal sealed partial class ProjectScheduler {
    private void CheckStoredAssignmentDates(ProjectTaskSchedule[] tasks) {
        if (tasks.Length == 0) return;
        var results = tasks.ToDictionary(t => t.TaskUid);
        foreach (var assignment in _document.Assignments) {
            _token.ThrowIfCancellationRequested();
            if (assignment.Task == null || !results.TryGetValue(assignment.Task.Uid, out var result)) continue;
            if (assignment.Start.HasValue && assignment.Start != result.Start || assignment.Finish.HasValue && assignment.Finish != result.Finish)
                Error("PROJECT_ASSIGNMENT_DATE_RECALCULATION_REQUIRED",
                    "The proposed task dates differ from stored assignment dates. Applying them requires assignment/work/curve rescheduling, which the date-only profile cannot perform.", assignment.Task);
            if (assignment.TimephasedData.Any(v => v.Type == ProjectTimephasedType.AssignmentRemainingWork && (!v.Start.HasValue || !v.Finish.HasValue || v.Start < result.Start || v.Finish > result.Finish)))
                Error("PROJECT_ASSIGNMENT_DATE_RECALCULATION_REQUIRED", "Stored remaining-work curves do not fit the proposed task dates. Calculate assignments before applying these dates.", assignment.Task);
        }
    }
    private void CheckSourceProfile() {
        if (_document.Resources.Any(resource => resource.TimephasedData.Any(v => !v.Type.HasValue)))
            Error("PROJECT_TIMEPHASED_TYPE_REQUIRED", "Resource timephased records require an explicit type before calculation.");
        if (_document.MpxSource?.Unmodeled.Count > 0)
            Error("PROJECT_MPX_SCHEDULING_PROFILE", "MPX contains unmodeled fields or records that may affect scheduling. Supply a fully typed scheduling model before calculation.");
        if (_document.AllTasks.Any(task => task.IsRecurring == true))
            _diagnostics.Add(ProjectDiagnostics.Create("PROJECT_EXPANDED_RECURRENCE", OfficeDiagnosticSeverity.Warning,
                "Calculation schedules the stored recurring occurrences independently. It does not infer or regenerate a recurrence rule from the series marker.", "/Project"));
        if (UsesStoredNativeWork) {
            _diagnostics.Add(ProjectDiagnostics.Create("PROJECT_NATIVE_LAG_COSTS", OfficeDiagnosticSeverity.Warning,
                "Dates and slack are calculated from the stored assignment work. Work, rates and costs stay as stored.", "/Project"));
        } else if (_document.NativeSource is { CanRecalculate: false } native) {
            if (_options.CalculateAssignments)
                Error("PROJECT_NATIVE_ASSIGNMENT_PROFILE", "Independent assignment calculation requires typed timephased and rate inputs; opaque native assignment profiles cannot be calculated.");
            if (native.HasOpaqueSubprojects)
                Error("PROJECT_SUBPROJECT_SCHEDULING", "The source contains unresolved subproject records. Calculate the complete schedule in its producer.");
            if (_options.RejectUnsupportedNativeTiming)
                CheckNativeDateProfile(native);
            else
                _diagnostics.Add(ProjectDiagnostics.Create("PROJECT_NATIVE_SCHEDULE_PROJECTION", OfficeDiagnosticSeverity.Warning,
                    "Calculation uses decoded scalar values and calendars. Unrecognized native contours, splits, assignment delays, and other opaque scheduling records are not interpreted; this is a projection of the supported model.", "/Project"));
        }
        foreach (var task in _document.AllTasks) {
            _token.ThrowIfCancellationRequested();
            if (task.TimephasedData.Any(v => !v.Type.HasValue))
                Error("PROJECT_TIMEPHASED_TYPE_REQUIRED", "Task timephased records require an explicit type before calculation.", task);
            if (!_options.CalculateAssignments && task.IgnoreResourceCalendar == true) {
                string location = "/Task[UID=" + task.Uid + "]/IgnoreResourceCalendar";
                if (!_options.RejectUnsupportedNativeTiming && _document.NativeSource is { CanRecalculate: false } imported &&
                    imported.Snapshot.TryGetValue(location, out var stored) && stored is true) {
                    _diagnostics.Add(ProjectDiagnostics.Create("PROJECT_NATIVE_RESOURCE_CALENDAR_PROFILE", OfficeDiagnosticSeverity.Warning,
                        "The native date projection uses the task calendar without recalculating individual assignments.", location));
                } else {
                    Error("PROJECT_TASK_SCHEDULING_PROFILE", "Ignoring resource calendars requires independent assignment calculation.", task);
                }
            }
            if (task.LevelingDelay?.Value > 0 && _document.Settings.ScheduleFromStart == false)
                Error("PROJECT_LEVELING_BACKWARD", "Preserved leveling delays require forward scheduling; clear them explicitly before scheduling backward.", task);
            if (task.Subproject != null) {
                Error("PROJECT_SUBPROJECT_SCHEDULING", "An inserted schedule cannot be calculated from the parent task alone.", task);
                continue;
            }
            var source = _document.Source?.Element(task);
            if (source == null) continue;
            if (Enabled(source, "ExternalTask") || Enabled(source, "IsSubproject") ||
                (!_options.CalculateAssignments && Enabled(source, "IgnoreResourceCalendar")) || source.Element(source.Name.Namespace + "RecurringTask") != null)
                Error("PROJECT_TASK_SCHEDULING_PROFILE", "External tasks, opaque recurrence rules, and ignored resource calendars require additional scheduling semantics.", task);
        }
        foreach (var assignment in _document.Assignments) {
            _token.ThrowIfCancellationRequested();
            if (assignment.TimephasedData.Any(v => !v.Type.HasValue))
                Error("PROJECT_TIMEPHASED_TYPE_REQUIRED", "Assignment timephased records require an explicit type before calculation.", assignment.Task);
            if (assignment.Resource != null && !assignment.Resource.Type.HasValue)
                Error("PROJECT_RESOURCE_TYPE_REQUIRED", "An assigned resource requires an explicit type before scheduling.", assignment.Task);
            if (_options.CalculateAssignments && assignment.Task?.IsSummary == true)
                Error("PROJECT_SUMMARY_ASSIGNMENT_PROFILE", "Direct summary-task assignments are not part of independent assignment calculation. Assign resources to leaf tasks before calculating summary rollups.", assignment.Task);
            if (!_options.CalculateAssignments && (assignment.DelayMinutes > 0 || assignment.WorkContour.HasValue && assignment.WorkContour != ProjectWorkContour.Flat))
                Error("PROJECT_ASSIGNMENT_SCHEDULING_PROFILE", "Assignment delays and non-flat contours require independent assignment scheduling.", assignment.Task);
            if (!_options.CalculateAssignments && (assignment.ActualStart.HasValue || assignment.ActualFinish.HasValue || assignment.ActualWork?.Minutes > 0 || assignment.PercentWorkComplete > 0
                || assignment.TimephasedData.Any(v => v.Type == ProjectTimephasedType.AssignmentActualWork || v.Type == ProjectTimephasedType.AssignmentActualOvertimeWork)))
                Error("PROJECT_PROGRESS_SCHEDULING", "Assignment progress requires interval-aware rescheduling.", assignment.Task);
            var source = _document.Source?.Element(assignment);
            if (source != null && ((!_options.CalculateAssignments && (Nonzero(source, "Delay") || Nonzero(source, "WorkContour"))) || Nonzero(source, "LevelingDelay")))
                Error("PROJECT_ASSIGNMENT_SCHEDULING_PROFILE", "Assignment delays, non-flat work contours, and leveling delays require independent assignment scheduling.", assignment.Task);
        }
    }
    private void CheckNativeDateProfile(ProjectNativeSource source) {
        if (source.Info.Profile != ProjectNativeProfile.Mpp14 || source.Info.IsTemplate) {
            Error("PROJECT_NATIVE_SCHEDULE_PROFILE", "Qualified native date calculation requires an MPP14 project. Use MSPDI XML or explicitly select native projection for this input.");
            return;
        }
        if (!source.SchedulingProfileInspected) {
            Error("PROJECT_NATIVE_SCHEDULE_PROFILE", "Native scheduling records have not been assessed for this output. Reopen it before calculating qualified dates.");
            return;
        }
        if (source.SchedulingProfileIssue is OfficeDiagnostic issue)
            _diagnostics.Add(issue);
    }

    private static bool Enabled(XElement source, string name) {
        string? value = source.Element(source.Name.Namespace + name)?.Value;
        return value == "1" || string.Equals(value, "true", StringComparison.OrdinalIgnoreCase);
    }
    private static bool Nonzero(XElement source, string name) {
        string? value = source.Element(source.Name.Namespace + name)?.Value;
        if (string.IsNullOrWhiteSpace(value)) return false;
        if (decimal.TryParse(value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var number)) return number != 0;
        try { return System.Xml.XmlConvert.ToTimeSpan(value) != TimeSpan.Zero; }
        catch (FormatException) { return true; }
        catch (OverflowException) { return true; }
    }
}
