namespace OfficeIMO.Project;

public sealed partial class ProjectDocument {
    /// <summary>Returns the tasks, resources, assignments and calendars as tables for CSV, Excel or your own code.</summary>
    /// <remarks>Links between tasks, baselines, custom fields, rates and calendar exceptions are not part of the tables.
    /// <see cref="ProjectDataExportResult.Report"/> lists what this project has that the tables leave out. Save Project XML to transfer everything.</remarks>
    public ProjectDataExportResult ExportTables(int maxRows = 100000, int maxCells = 2000000, CancellationToken cancellationToken = default) {
        EnsureNotDisposed();
        if (HasActiveUpdate) throw new InvalidOperationException("Finish the update scope before exporting tables.");
        if (maxRows < 1) throw new ArgumentOutOfRangeException(nameof(maxRows));
        if (maxCells < 1) throw new ArgumentOutOfRangeException(nameof(maxCells));
        if ((long)TaskIndex.Count + Resources.Count + Assignments.Count + Calendars.Count > maxRows) throw new InvalidOperationException("Table export exceeds maxRows.");
        long cells = (long)TaskIndex.Count * ProjectDataSchema.TaskFields.Length + (long)Resources.Count * ProjectDataSchema.ResourceFields.Length
            + (long)Assignments.Count * ProjectDataSchema.AssignmentFields.Length + (long)Calendars.Count * ProjectDataSchema.CalendarFields.Length;
        if (cells > maxCells) throw new InvalidOperationException("Table export exceeds maxCells.");
        long revision = Revision;
        string?[] Values(params object?[] values) { cancellationToken.ThrowIfCancellationRequested(); return values.Select(ProjectDataSchema.Text).ToArray(); }
        var tasks = ProjectDataSchema.Export(ProjectDataKind.Tasks, AllTasks.Select(t => Values(t.Uid, t.Name, t.Parent?.Uid, t.IsSummary, t.Calendar?.Uid,
            t.Start, t.Finish, t.Duration is ProjectDuration duration ? ProjectTimeUnits.Minutes(duration, Settings) : (decimal?)null,
            t.Duration?.IsElapsed, t.Work?.Minutes, t.Cost, t.PercentComplete)), maxRows, maxCells);
        var resources = ProjectDataSchema.Export(ProjectDataKind.Resources, Resources.Select(r => Values(r.Uid, r.Name, r.Type, r.Calendar?.Uid, r.MaxUnits?.Value)), maxRows, maxCells);
        var assignments = ProjectDataSchema.Export(ProjectDataKind.Assignments, Assignments.Select(a => Values(a.Uid, a.Task?.Uid, a.Resource?.Uid ?? (a.SourceResourceUid < 0 ? -1 : a.SourceResourceUid), a.Units?.Value,
            a.Start, a.Finish, a.Work?.Minutes, a.Cost)), maxRows, maxCells);
        var calendars = ProjectDataSchema.Export(ProjectDataKind.Calendars, Calendars.Select(c => Values(c.Uid, c.Name, c.BaseCalendar?.Uid,
            ProjectDataSchema.WeekDay(c, DayOfWeek.Sunday), ProjectDataSchema.WeekDay(c, DayOfWeek.Monday), ProjectDataSchema.WeekDay(c, DayOfWeek.Tuesday),
            ProjectDataSchema.WeekDay(c, DayOfWeek.Wednesday), ProjectDataSchema.WeekDay(c, DayOfWeek.Thursday), ProjectDataSchema.WeekDay(c, DayOfWeek.Friday),
            ProjectDataSchema.WeekDay(c, DayOfWeek.Saturday))), maxRows, maxCells);
        if (Revision != revision) throw new InvalidOperationException("The project changed during table export.");
        cancellationToken.ThrowIfCancellationRequested();
        var report = new ProjectReport(Revision, TableOmissions());
        return new ProjectDataExportResult(new[] { tasks, resources, assignments, calendars }, report);
    }

    private IEnumerable<OfficeDiagnostic> TableOmissions() {
        static OfficeDiagnostic Omitted(string code, int count, string what) => ProjectDiagnostics.Create("PROJECT_TABLE_" + code,
            OfficeDiagnosticSeverity.Warning, $"Not in the tables: {what} ({count}).", "/Project", OfficeConversionLossKind.Omission);
        var tasks = AllTasks.ToArray();
        var entities = tasks.Cast<ProjectEntity>().Concat(Resources).Concat(Assignments).ToArray();
        yield return ProjectDiagnostics.Create("PROJECT_TABLE_FIELDS", OfficeDiagnosticSeverity.Information,
            "The tables hold stored values for their mapped columns only. Durations are in minutes without their display unit. Project settings, field definitions, time-phased values and other fields are not included.",
            "/Project", OfficeConversionLossKind.Omission);
        if (Dependencies.Count > 0) yield return Omitted("DEPENDENCIES", Dependencies.Count, "links between tasks");
        int baselines = tasks.Sum(t => t.Baselines.Count) + Resources.Sum(r => r.Baselines.Count) + Assignments.Sum(a => a.Baselines.Count);
        if (baselines > 0) yield return Omitted("BASELINES", baselines, "stored baselines");
        int customFields = tasks.Sum(t => t.CustomFields.Count) + Resources.Sum(r => r.CustomFields.Count) + Assignments.Sum(a => a.CustomFields.Count);
        if (customFields > 0) yield return Omitted("CUSTOM_FIELDS", customFields, "custom-field values");
        int outlineCodes = tasks.Sum(t => t.OutlineCodes.Count) + Resources.Sum(r => r.OutlineCodes.Count);
        if (outlineCodes > 0) yield return Omitted("OUTLINE_CODES", outlineCodes, "outline-code values");
        int notes = entities.OfType<IProjectNoteOwner>().Count(e => !string.IsNullOrEmpty(e.Notes));
        if (notes > 0) yield return Omitted("NOTES", notes, "notes");
        int exceptions = Calendars.Sum(c => c.Exceptions.Count + c.WorkWeeks.Count);
        if (exceptions > 0) yield return Omitted("CALENDAR_EXCEPTIONS", exceptions, "calendar exceptions and work weeks");
        int rates = Resources.Count(r => r.StandardRate != null || r.OvertimeRate != null || r.CostPerUse != null || r.Rates.Count > 0);
        if (rates > 0) yield return Omitted("RATES", rates, "resource cost rates");
    }
}
