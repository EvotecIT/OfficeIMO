using System.Xml;

namespace OfficeIMO.Project;

public sealed partial class ProjectDocument {
    private ProjectFileFormat _associatedFormat;

    /// <summary>Loads a document template into an unassociated editable project; saving cannot overwrite the template implicitly.</summary>
    /// <remarks>Template objects, identities, stored dates, and inert content are retained. This does not instantiate Global.mpt or execute macros.</remarks>
    public static ProjectDocument CreateFromTemplate(string path, ProjectLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        LoadTemplate(options, () => Load(path, options, cancellationToken));

    /// <summary>Loads caller-owned template bytes into an unassociated editable project. The input is never rebound as the save destination.</summary>
    public static ProjectDocument CreateFromTemplate(Stream stream, ProjectLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        LoadTemplate(options, () => Load(stream, options, cancellationToken));

    private static ProjectDocument LoadTemplate(ProjectLoadOptions? options, Func<ProjectDocument> load) {
        if (options?.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose || options?.AccessMode == OfficeDocumentAccessMode.ReadOnly)
            throw new ArgumentException("Template authoring requires explicit persistence and read/write access.", nameof(options));
        var document = load();
        document._path = null; document._associatedStream = null; document._associatedFormat = document.NativeInfo?.Profile.Format(false) ?? ProjectFileFormat.Mpp14;
        document._savedRevision = -1;
        return document;
    }

    private ProjectFileFormat ResolveFormat(ProjectSaveOptions options, string? path = null) {
        options.Validate();
        ProjectFileFormat requested = options.Format;
        if (path != null) {
            var inferred = FormatFromPath(path);
            if (requested != ProjectFileFormat.Auto && requested != inferred &&
                !(inferred == ProjectFileFormat.Mpp14 && (requested == ProjectFileFormat.Mpp12 || requested == ProjectFileFormat.Mpp9 || requested == ProjectFileFormat.Mpp8)) &&
                !(inferred == ProjectFileFormat.Mpt14 && (requested == ProjectFileFormat.Mpt12 || requested == ProjectFileFormat.Mpt9 || requested == ProjectFileFormat.Mpt8)))
                throw new ArgumentException("The requested Project format does not match the destination extension.", nameof(options));
            if (requested != ProjectFileFormat.Auto) return requested;
            if (IsNativeFormat(inferred)) {
                var profile = IsNativeFormat(_associatedFormat)
                    ? ProjectNativeProfile.ForFormat(_associatedFormat) : NativeInfo?.Profile;
                if (profile != null) return profile.Format(inferred == ProjectFileFormat.Mpt14);
            }
            return inferred;
        }
        if (requested != ProjectFileFormat.Auto) return requested;
        if (_associatedFormat != ProjectFileFormat.Auto) return _associatedFormat;
        return MpxSource != null ? ProjectFileFormat.Mpx4 : NativeInfo == null ? ProjectFileFormat.Xml : NativeInfo.Profile.Format(NativeInfo.IsTemplate);
    }
    private static bool IsNativeFormat(ProjectFileFormat format) => format != ProjectFileFormat.Auto && format != ProjectFileFormat.Xml && format != ProjectFileFormat.Mpx4;
    private static ProjectFileFormat FormatFromPath(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        RejectGlobalTemplate(path);
        return System.IO.Path.GetExtension(path).ToLowerInvariant() switch {
            ".xml" => ProjectFileFormat.Xml, ".mpp" => ProjectFileFormat.Mpp14, ".mpt" => ProjectFileFormat.Mpt14,
            ".mpx" => ProjectFileFormat.Mpx4,
            _ => throw new NotSupportedException("Qualified Project output extensions are .xml, .mpp, .mpt, and .mpx.") };
    }
    internal static void RejectGlobalTemplate(Stream stream) {
        if (stream is FileStream file) RejectGlobalTemplate(file.Name);
    }
    internal static void RejectGlobalTemplate(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        if (string.Equals(path.Substring(Math.Max(path.LastIndexOf('/'), path.LastIndexOf('\\')) + 1).TrimEnd(' ', '.'), "Global.mpt", StringComparison.OrdinalIgnoreCase))
            throw new NotSupportedException("Global.mpt is an application-wide store, not a qualified document template.");
    }
    private ProjectSaveOptions PrepareSave(ProjectSaveOptions? options, string? path = null) {
        var copy = options?.Clone() ?? new ProjectSaveOptions();
        copy.Format = ResolveFormat(copy, path);
        if (copy.Format == ProjectFileFormat.Xml && (NativeSource != null || MpxSource != null))
            copy.PreserveUnchangedBytes = false;
        return copy;
    }

    private bool CanRetainNative(ProjectSaveOptions options, ProjectFileFormat format) => NativeSource != null && NativeSource.ModelRevision == Revision && !_batchChanged
        && options.PreserveUnchangedBytes && format != ProjectFileFormat.Xml && format == NativeInfo!.Profile.Format(NativeInfo.IsTemplate);

    private ProjectReport AssessFormat(ProjectSaveOptions options, CancellationToken token, bool includeWriterPlan = true) {
        var format = options.Format;
        token.ThrowIfCancellationRequested();
        if (CanRetainNative(options, format)) {
            var retained = NativeSource!.UnrepresentedValues.ToList();
            AddRetainedOutputLimit(retained, NativeSource.Bytes, options);
            return new ProjectReport(Revision, retained);
        }
        if (format == ProjectFileFormat.Mpx4 && ProjectMpxWriter.CanRetain(this, options)) return ProjectMpxWriter.Plan(this, options, false, token).Report;
        var diagnostics = Validate(token).Diagnostics.ToList();
        if (format == ProjectFileFormat.Mpx4 && Calendars.Any(c => c.HasUnqualifiedNativeRecurrence ||
            c.Exceptions.Any(e => e.HasUnqualifiedRecurrence || e.Pattern != null)))
            diagnostics.Add(ProjectDiagnostics.Create("PROJECT_MPX_CALENDAR_RECURRENCE", OfficeDiagnosticSeverity.Error,
                "MPX cannot represent this recurring calendar exception as a continuous date range.", "/Calendars"));
        if (format == ProjectFileFormat.Xml) AddXmlRangeDiagnostics(diagnostics, token);
        if (format == ProjectFileFormat.Xml) {
            foreach (var task in AllTasks) {
                token.ThrowIfCancellationRequested();
                if (!ProjectXmlValue.TryTaskDurationFormat(task, out _))
                    diagnostics.Add(ProjectDiagnostics.Create("PROJECT_XML_DURATION_FORMAT", OfficeDiagnosticSeverity.Error,
                        "XML task duration, actual duration, and remaining duration share one format. Use the same unit and flags.", "/Task[UID=" + task.Uid + "]"));
            }
        }
        if (includeWriterPlan && format == ProjectFileFormat.Xml && !diagnostics.Any(d => d.Severity == OfficeDiagnosticSeverity.Error)
            && !ProjectXmlCodec.IsWithinOutputLimit(this, options, token))
            diagnostics.Add(XmlOutputLimitDiagnostic());
        if ((NativeSource != null || Source != null) && (format == ProjectFileFormat.Mpx4 ||
            (format == ProjectFileFormat.Xml && NativeSource != null) ||
            (IsNativeFormat(format) && NativeInfo?.Profile != ProjectNativeProfile.ForFormat(format)))) {
            if (NativeSource?.HasOpaqueSubprojects == true)
                diagnostics.Add(ProjectDiagnostics.Create("PROJECT_NATIVE_SUBPROJECT_LOSS", OfficeDiagnosticSeverity.Warning,
                    "Unresolved subproject records are omitted during conversion.", "/Project/Subprojects", OfficeConversionLossKind.Omission));
            foreach (var task in AllTasks) {
                token.ThrowIfCancellationRequested();
                if (task.Subproject != null) diagnostics.Add(ProjectDiagnostics.Create("PROJECT_SUBPROJECT_LOSS", OfficeDiagnosticSeverity.Warning,
                    "Conversion omits the inserted schedule link and its read-only state.", $"/Task[UID={task.Uid}]/Subproject", OfficeConversionLossKind.Omission));
            }
        }
        if (format == ProjectFileFormat.Mpx4) {
            diagnostics.RemoveAll(d => d.Code == "PROJECT_OPAQUE_REFERENCES");
            if (includeWriterPlan && !diagnostics.Any(d => d.Severity == OfficeDiagnosticSeverity.Error))
                diagnostics.AddRange(ProjectMpxWriter.Plan(this, options, false, token).Report.Diagnostics);
        } else if (IsNativeFormat(format)) {
            diagnostics.RemoveAll(d => d.Code == "PROJECT_OPAQUE_REFERENCES");
            if (MpxSource != null) diagnostics.AddRange(MpxSource.Unmodeled.Select(d => ProjectDiagnostics.Create("PROJECT_MPX_CONVERSION_LOSS", OfficeDiagnosticSeverity.Warning, d.Message + " This source content is omitted during conversion.", d.Location, OfficeConversionLossKind.Omission)));
            if (includeWriterPlan && !diagnostics.Any(d => d.Severity == OfficeDiagnosticSeverity.Error))
                diagnostics.AddRange(ProjectNativeWriter.Plan(this, options, false, token).Report.Diagnostics);
        } else if (NativeSource is { CanRebuildFromModel: false }) {
            if (Settings.CurrencyCode == null) diagnostics.Add(ProjectDiagnostics.Create("PROJECT_CURRENCY_CODE", OfficeDiagnosticSeverity.Error,
                "Set a currency code before converting this native project to MSPDI.", "/Project/CurrencyCode"));
            void Loss(string code, string message, string location = "/") => diagnostics.Add(ProjectDiagnostics.Create(code, OfficeDiagnosticSeverity.Warning, message, location, OfficeConversionLossKind.Omission));
            Loss("PROJECT_NATIVE_PRESENTATION_LOSS", "Native views, filters, groups, drawings, report definitions, and other unmodeled records are omitted from XML output.");
            Loss("PROJECT_NATIVE_CURVE_LOSS", "XML includes modeled work intervals, rates and scalar totals. Other native timephased work, cost and rate records are omitted.");
            Loss("PROJECT_NATIVE_CUSTOM_METADATA_LOSS", "Unmodeled custom-field formulas, lookups, graphical indicators, and enterprise metadata are omitted. Modeled aliases and scalar values are retained.");
            foreach (var diagnostic in ReadDiagnostics.Where(d => d.Code == "PROJECT_NATIVE_CALENDAR_METADATA"))
                Loss(diagnostic.Code + "_LOSS", diagnostic.Message, diagnostic.Location ?? "/");
            if (NativeInfo!.HasMacroStorage) Loss("PROJECT_NATIVE_MACRO_LOSS", "Inert native VBA storage is omitted from XML.");
            if (NativeInfo.HasEmbeddedContent) Loss("PROJECT_NATIVE_EMBEDDED_LOSS", "Inert embedded native content is omitted from XML.");
            if (NativeInfo.HasSignatureStorage) Loss("PROJECT_NATIVE_SIGNATURE_LOSS", "Native signatures do not apply to the converted XML and are omitted.");
        }
        if (format == ProjectFileFormat.Xml || format == ProjectFileFormat.Mpx4)
            ProjectNativeNotes.AssessPlainText(this, diagnostics, token);
        if (format == ProjectFileFormat.Xml && MpxSource != null) {
            if (Settings.CurrencyCode == null) diagnostics.Add(ProjectDiagnostics.Create("PROJECT_CURRENCY_CODE", OfficeDiagnosticSeverity.Error,
                "Set a currency code before converting MPX to MSPDI; an MPX symbol does not identify a currency unambiguously.", "/Project/CurrencyCode"));
            diagnostics.AddRange(MpxSource.Unmodeled.Select(d => ProjectDiagnostics.Create("PROJECT_MPX_CONVERSION_LOSS", OfficeDiagnosticSeverity.Warning, d.Message + " This source content is omitted during conversion.", d.Location, OfficeConversionLossKind.Omission)));
        }
        if (format != ProjectFileFormat.Mpx4 && MpxSource?.Comments.Count > 0) diagnostics.Add(ProjectDiagnostics.Create("PROJECT_MPX_COMMENT_LOSS", OfficeDiagnosticSeverity.Warning,
            "MPX comment records have no model mapping and are omitted during conversion.", "/", OfficeConversionLossKind.Omission));
        return new ProjectReport(Revision, diagnostics);
    }
    private void AddXmlRangeDiagnostics(List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        const decimal maximum = decimal.MaxValue / 100m;
        const decimal minimum = decimal.MinValue / 100m;
        void Check(decimal? value, string location) {
            if (value < minimum || value > maximum)
                diagnostics.Add(ProjectDiagnostics.Create("PROJECT_COST_RANGE", OfficeDiagnosticSeverity.Error,
                    "The cost exceeds the range representable in Project's hundredths-based storage.", location));
        }
        void CheckWork(ProjectWork? value, string location) {
            if (!value.HasValue) return;
            try {
                decimal ticks = value.Value.Ticks;
                _ = checked((long)decimal.Round(ticks, 0, MidpointRounding.AwayFromZero));
                if (ticks != decimal.Truncate(ticks))
                    diagnostics.Add(ProjectDiagnostics.Create("PROJECT_XML_WORK_PRECISION", OfficeDiagnosticSeverity.Error,
                        "Project XML work requires a value that converts to whole TimeSpan ticks.", location));
            }
            catch (OverflowException) {
                diagnostics.Add(ProjectDiagnostics.Create("PROJECT_XML_WORK_RANGE", OfficeDiagnosticSeverity.Error,
                    "The work exceeds the duration range representable in Project XML.", location));
            }
        }
        void CheckDuration(ProjectDuration? value, string location) {
            if (!value.HasValue) return;
            try {
                decimal ticks = ProjectTimeUnits.Ticks(value.Value, Settings);
                _ = ProjectXmlValue.Duration(value, this);
                if (ticks != decimal.Truncate(ticks))
                    diagnostics.Add(ProjectDiagnostics.Create("PROJECT_XML_DURATION_PRECISION", OfficeDiagnosticSeverity.Error,
                        "Project XML durations require a value that converts to whole TimeSpan ticks.", location));
            }
            catch (OverflowException) {
                diagnostics.Add(ProjectDiagnostics.Create("PROJECT_XML_DURATION_RANGE", OfficeDiagnosticSeverity.Error,
                    "The duration exceeds the range representable in Project XML.", location));
            }
        }
        void CheckTenths(decimal? value, string location) {
            if (!value.HasValue) return;
            try {
                decimal scaled = checked(value.Value * 10m);
                if (scaled != decimal.Truncate(scaled))
                    diagnostics.Add(ProjectDiagnostics.Create("PROJECT_XML_TENTHS_PRECISION", OfficeDiagnosticSeverity.Error,
                        "The value must use whole tenths for Project XML.", location));
            }
            catch (OverflowException) {
                diagnostics.Add(ProjectDiagnostics.Create("PROJECT_XML_TENTHS_RANGE", OfficeDiagnosticSeverity.Error,
                    "The value exceeds the tenths-based range representable in Project XML.", location));
            }
        }
        void Baselines(ProjectCollection<ProjectBaseline> baselines, string location) {
            for (int index = 0; index < baselines.Count; index++) {
                token.ThrowIfCancellationRequested();
                var baseline = baselines[index]; string path = location + "/Baseline[" + index + "]";
                Check(baseline.Cost, path + "/Cost"); Check(baseline.FixedCost, path + "/FixedCost");
                Check(baseline.PlannedValue, path + "/BCWS"); Check(baseline.EarnedValue, path + "/BCWP");
                CheckDuration(baseline.Duration, path + "/Duration"); CheckWork(baseline.Work, path + "/Work");
            }
        }
        foreach (var field in ProjectModelSnapshot.Capture(this, token)) {
            token.ThrowIfCancellationRequested();
            if (field.Value is not string text) continue;
            try { XmlConvert.VerifyXmlChars(text); }
            catch (XmlException) {
                diagnostics.Add(ProjectDiagnostics.Create("PROJECT_XML_TEXT", OfficeDiagnosticSeverity.Error,
                    "The text contains a character that XML 1.0 cannot represent.", field.Key));
            }
        }
        int taskRow = 0;
        var tasksWithAssignmentProgress = ProjectXmlCodec.TasksWithAssignmentProgress(this, token);
        foreach (var task in AllTasks) {
            token.ThrowIfCancellationRequested(); string path = "/Task[UID=" + task.Uid + "]";
            int? writtenDisplayId = ProjectXmlCodec.WrittenTaskDisplayId(this, task, ref taskRow);
            if (writtenDisplayId != task.DisplayId)
                diagnostics.Add(ProjectDiagnostics.Create("PROJECT_XML_TASK_ROWS", OfficeDiagnosticSeverity.Warning,
                    "Project XML assigns task display IDs from the current outline order; this value becomes " + writtenDisplayId + ".",
                    path + "/DisplayId", true));
            if (ProjectXmlCodec.NeedsRemainingDuration(this, task)) {
                if (ProjectXmlCodec.HasProgress(task, tasksWithAssignmentProgress))
                    diagnostics.Add(ProjectDiagnostics.Create("PROJECT_XML_REMAINING_DURATION_REQUIRED", OfficeDiagnosticSeverity.Warning,
                        "Set an explicit remaining duration for a task with progress so Project can import its duration correctly.",
                        path + "/RemainingDuration", OfficeConversionLossKind.Omission));
                else {
                    // A loaded MPX or MPP task has an outline level from its source.
                    bool imported = task.SourceOutlineLevel.HasValue;
                    diagnostics.Add(ProjectDiagnostics.Create("PROJECT_XML_REMAINING_DURATION_DEFAULT",
                        imported ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information,
                        "Project XML writes the task duration as the initial remaining duration for an unstarted task.",
                        path + "/RemainingDuration", imported));
                }
            }
            Check(task.Cost, path + "/Cost"); Check(task.ActualCost, path + "/ActualCost");
            Check(task.RemainingCost, path + "/RemainingCost"); Check(task.FixedCost, path + "/FixedCost");
            CheckDuration(task.Duration, path + "/Duration"); CheckDuration(task.ActualDuration, path + "/ActualDuration");
            CheckDuration(task.RemainingDuration, path + "/RemainingDuration");
            CheckWork(task.Work, path + "/Work"); CheckWork(task.ActualWork, path + "/ActualWork");
            CheckWork(task.RemainingWork, path + "/RemainingWork");
            CheckTenths(task.TotalSlackMinutes, path + "/TotalSlack"); CheckTenths(task.FreeSlackMinutes, path + "/FreeSlack");
            Baselines(task.Baselines, path);
        }
        foreach (var resource in Resources) {
            token.ThrowIfCancellationRequested(); string path = "/Resource[UID=" + resource.Uid + "]";
            Check(resource.CostPerUse, path + "/CostPerUse"); Check(resource.Cost, path + "/Cost");
            Check(resource.ActualCost, path + "/ActualCost"); Check(resource.RemainingCost, path + "/RemainingCost");
            CheckWork(resource.Work, path + "/Work"); CheckWork(resource.ActualWork, path + "/ActualWork");
            CheckWork(resource.RemainingWork, path + "/RemainingWork");
            for (int index = 0; index < resource.Rates.Count; index++) Check(resource.Rates[index].CostPerUse, path + "/Rate[" + index + "]/CostPerUse");
            Baselines(resource.Baselines, path);
        }
        foreach (var assignment in Assignments) {
            token.ThrowIfCancellationRequested(); string path = "/Assignment[UID=" + assignment.Uid + "]";
            Check(assignment.Cost, path + "/Cost"); Check(assignment.ActualCost, path + "/ActualCost");
            Check(assignment.RemainingCost, path + "/RemainingCost");
            CheckWork(assignment.Work, path + "/Work"); CheckWork(assignment.ActualWork, path + "/ActualWork");
            CheckWork(assignment.RemainingWork, path + "/RemainingWork"); CheckWork(assignment.OvertimeWork, path + "/OvertimeWork");
            CheckWork(assignment.ActualOvertimeWork, path + "/ActualOvertimeWork");
            CheckTenths(assignment.DelayMinutes, path + "/Delay"); Baselines(assignment.Baselines, path);
        }
    }
    private static void AddRetainedOutputLimit(List<OfficeDiagnostic> diagnostics, byte[] bytes, ProjectSaveOptions options) {
        if (bytes.LongLength > options.MaxOutputBytes) diagnostics.Add(ProjectDiagnostics.Create("PROJECT_OUTPUT_LIMIT",
            OfficeDiagnosticSeverity.Error, "Retained output exceeds MaxOutputBytes.", "/"));
    }
}
