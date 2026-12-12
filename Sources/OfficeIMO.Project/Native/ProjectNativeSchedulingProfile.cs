namespace OfficeIMO.Project;

/// <summary>Recognizes native records that fall outside the qualified MPP14 date-only calculation profile.</summary>
internal static partial class ProjectNativeSchedulingProfile {
    internal const uint CriticalSlackLimit = 0x02400014;
    internal const uint MultipleCriticalPaths = 0x02400039;
    internal const uint SubprojectCount = 0x02400084;
    internal const uint SubprojectData = 0x024000a2;
    internal const uint SubprojectTaskCount = 0x024000a4;
    internal const uint TaskLevelingDelay = 0x0b400014;
    internal const uint TaskLevelingDelayFormat = 0x0b4000b2;

    private const uint RecurringTaskData = 0x0b4000cb;
    internal const uint IgnoreResourceCalendar = 0x0b40018f;
    internal const uint AssignmentDelay = 0x0f400019;
    internal const uint AssignmentContourFlag = 0x0f400028;
    internal const uint RemainingWorkCurve = 0x0f400031;
    internal const uint HasActualWorkCurve = 0x0f400029;
    internal const uint ActualWorkCurve = 0x0f400032;
    private const uint AssignmentLevelingDelay = 0x0f400091;

    internal static bool SupportsCriticalLimit(int days) => days is >= 0 and <= 2;
    internal static bool SupportsDelayFormat(int? format) => format is 4 or 6 or 8 or 10;

    internal static OfficeDiagnostic? CheckProperties(Dictionary<uint, ProjectNativeValue> properties) {
        if (Get(CriticalSlackLimit) is ProjectNativeValue limit && (limit.Length != 4 || !SupportsCriticalLimit(limit.Int32())) ||
            Get(MultipleCriticalPaths) is ProjectNativeValue paths && (paths.Length != 2 || paths.UInt16() > 1))
            return Issue("PROJECT_NATIVE_CRITICAL_PATH_PROFILE", "Native critical paths require a threshold of zero to two days and a valid multiple-path flag.", "/Project/Settings");
        if (HasSubprojects(properties))
            return Issue("PROJECT_NATIVE_SUBPROJECT_PROFILE", "The native subproject catalog is outside the empty profile.", "/Project/Subprojects");
        return null;

        ProjectNativeValue? Get(uint key) => properties.TryGetValue(key, out var value) ? value : null;
    }

    internal static OfficeDiagnostic? CheckTask(ProjectNativeRecord task, ProjectDocument document, out ProjectDuration? delay) {
        delay = null;
        try {
            if (task.Value(TaskLevelingDelay) is ProjectNativeValue stored) {
                if (stored.Length == 4 && stored.Int32() >= 0 && task.Value(TaskLevelingDelayFormat)?.Length == 2 &&
                    SupportsDelayFormat(task.Integer(TaskLevelingDelayFormat))) {
                    delay = ProjectNativeCodec.Duration(task, TaskLevelingDelay, TaskLevelingDelayFormat, document);
                } else if (IsNonDefault(stored, 4)) {
                    return Issue("PROJECT_NATIVE_LEVELING_PROFILE", "The native task delay requires nonnegative elapsed minutes, hours, days or weeks.", TaskLocation(task) + "/LevelingDelay");
                }
            }
            if (task.Value(RecurringTaskData) is ProjectNativeValue recurrence && recurrence.Length != 0)
                return Issue("PROJECT_NATIVE_RECURRENCE_PROFILE", "The task has a native recurrence record.", TaskLocation(task) + "/Recurrence");
            if (task.Boolean(IgnoreResourceCalendar) == true)
                return Issue("PROJECT_NATIVE_RESOURCE_CALENDAR_PROFILE", "Ignoring a resource calendar requires independent assignment scheduling.", TaskLocation(task) + "/IgnoreResourceCalendar");
            return null;
        } catch (InvalidDataException) {
            return Issue("PROJECT_NATIVE_SCHEDULE_PROFILE", "Optional native task scheduling metadata could not be assessed.", TaskLocation(task));
        }
    }

    internal static OfficeDiagnostic? CheckAssignment(ProjectNativeRecord assignment) {
        try {
            if (IsNonDefault(assignment.Value(AssignmentDelay), 4) || IsNonDefault(assignment.Value(AssignmentLevelingDelay), 4))
                return Issue("PROJECT_NATIVE_ASSIGNMENT_DELAY_PROFILE", "The assignment has a non-default native delay or leveling delay.", AssignmentLocation(assignment) + "/Delay");
            if (assignment.Boolean(AssignmentContourFlag) == true)
                return Issue("PROJECT_NATIVE_WORK_CURVE_PROFILE", "The assignment has a native custom work contour.", AssignmentLocation(assignment) + "/TimephasedData");
            if (assignment.Value(ActualWorkCurve).HasValue)
                return Issue("PROJECT_NATIVE_WORK_CURVE_PROFILE", "The assignment has a native actual-work curve.", AssignmentLocation(assignment) + "/TimephasedData");
            if (assignment.Value(RemainingWorkCurve) is ProjectNativeValue work && !IsDefaultRemainingWorkRecord(work))
                return Issue("PROJECT_NATIVE_WORK_CURVE_PROFILE", "The native remaining-work record is outside the qualified default layout.", AssignmentLocation(assignment) + "/TimephasedData");
            return null;
        } catch (InvalidDataException) {
            return Issue("PROJECT_NATIVE_SCHEDULE_PROFILE", "Optional native assignment scheduling metadata could not be assessed.", AssignmentLocation(assignment));
        }
    }

    private static string TaskLocation(ProjectNativeRecord task) => "/Task[UID=" + task.Uid + "]";
    private static string AssignmentLocation(ProjectNativeRecord assignment) => "/Assignment[UID=" + assignment.Uid + "]";

    internal static bool HasSubprojects(Dictionary<uint, ProjectNativeValue> properties) =>
        properties.TryGetValue(SubprojectCount, out var count) && IsNonDefault(count, 4) ||
        properties.TryGetValue(SubprojectTaskCount, out var tasks) && IsNonDefault(tasks, 4) ||
        properties.TryGetValue(SubprojectData, out var data) && !IsEmptySubprojectCatalog(data);

    // The Project 2024 producer fixtures store a four-word empty catalog even when there are no subprojects.
    private static bool IsEmptySubprojectCatalog(ProjectNativeValue value) =>
        value.Length == 16 && value.UInt32(0) == 16 && value.UInt32(4) == 1 && value.UInt32(8) == 12 && value.UInt32(12) == 0;

    // The 2024 flat-work controls store a 72-byte summary-only record. A zero segment
    // count alone is insufficient because the summary can still encode a non-flat contour.
    private static bool IsDefaultRemainingWorkRecord(ProjectNativeValue value) =>
        value.Length == 72 && value.UInt16(0) == 0 && value.UInt16(2) == 32 && value.UInt32(4) == 44 && value.UInt16(28) == 0;

    private static bool IsNonDefault(ProjectNativeValue? value, int expectedWidth) {
        if (!value.HasValue) return false;
        var field = value.Value;
        if (field.Length != expectedWidth) return true;
        return expectedWidth == 2 ? field.UInt16() != 0 : field.UInt32() != 0;
    }

    private static OfficeDiagnostic Issue(string code, string message, string location) =>
        ProjectDiagnostics.Create(code, OfficeDiagnosticSeverity.Error, message + " Export MSPDI XML or explicitly select native projection.", location);
}
