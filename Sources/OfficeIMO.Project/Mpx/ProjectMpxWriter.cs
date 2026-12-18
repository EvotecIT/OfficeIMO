using OfficeIMO.Core.Internal;
using System.Text;

namespace OfficeIMO.Project;

/// <summary>Canonical MPX output with a full typed-value inventory and pre-commit loss assessment.</summary>
internal sealed partial class ProjectMpxWriter {
    private readonly ProjectDocument _document;
    private readonly ProjectSaveOptions _options;
    private readonly CancellationToken _token;
    private readonly Dictionary<string, object?> _snapshot;
    private readonly HashSet<string> _handled = new HashSet<string>(StringComparer.Ordinal);
    private readonly List<OfficeDiagnostic> _diagnostics = new List<OfficeDiagnostic>();
    private readonly MemoryStream? _output;
    private long _length;
    private readonly char _separator;
    private readonly int _codePage;
    private readonly ProjectMpxValues _values;
    private readonly Dictionary<ProjectTask, int> _taskRows = new Dictionary<ProjectTask, int>();
    private readonly Dictionary<ProjectResource, int> _resourceRows = new Dictionary<ProjectResource, int>();
    private readonly Dictionary<ProjectCalendar, string> _calendarNames = new Dictionary<ProjectCalendar, string>();
    private ProjectMpxWriter(ProjectDocument document, ProjectSaveOptions options, bool serialize, CancellationToken token) {
        _document = document; _options = options; _token = token; _snapshot = ProjectModelSnapshot.Capture(document, token);
        _separator = options.MpxSeparator ?? document.MpxSource?.Separator ?? ',';
        _codePage = (int?)options.MpxEncoding ?? document.MpxSource?.CodePage ?? 1252;
        if (serialize) _output = new MemoryStream();
        _values = new ProjectMpxValues { MinutesPerDay = document.Settings.MinutesPerDay ?? 480, MinutesPerWeek = document.Settings.MinutesPerWeek ?? 2400 };
    }
    internal static bool CanRetain(ProjectDocument document, ProjectSaveOptions options) => options.PreserveUnchangedBytes && document.MpxSource != null
        && document.MpxSource.ModelRevision == document.Revision && !document.HasPendingBatchChanges
        && (!options.MpxEncoding.HasValue || (int)options.MpxEncoding.Value == document.MpxSource.CodePage)
        && (!options.MpxSeparator.HasValue || options.MpxSeparator.Value == document.MpxSource.Separator);
    internal static (ProjectReport Report, byte[]? Bytes) Plan(ProjectDocument document, ProjectSaveOptions options, bool serialize, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (CanRetain(document, options)) {
            var source = document.MpxSource!;
            var findings = source.Unrepresented.ToList();
            if (source.Bytes.LongLength > options.MaxOutputBytes) findings.Add(ProjectDiagnostics.Create("PROJECT_MPX_OUTPUT_LIMIT", OfficeDiagnosticSeverity.Error, "MPX exceeds MaxOutputBytes.", "/"));
            return (new ProjectReport(document.Revision, findings), serialize ? source.Bytes : null);
        }
        var writer = new ProjectMpxWriter(document, options, serialize, token);
        try {
            try { writer.Build(); }
            catch (OfficeLimitExceededException ex) when (OfficeIMO.Core.Internal.OfficeOutputLimit.Is(ex)) { writer.Diagnostic("PROJECT_MPX_OUTPUT_LIMIT", ex.Message, "/", false); }
            catch (Exception ex) when (ex is ArgumentException || ex is InvalidDataException || ex is OverflowException || ex is NotSupportedException || ex is FormatException) {
                writer.Diagnostic("PROJECT_MPX_UNREPRESENTABLE", ex.Message, "/", false);
            }
            var report = new ProjectReport(document.Revision, writer._diagnostics);
            return (report, serialize && !report.HasErrors && !(report.HasLoss && options.LossPolicy == OfficeLossPolicy.Fail) ? writer._output!.ToArray() : null);
        } finally { writer._output?.Dispose(); }
    }
    private void Diagnostic(string code, string message, string path, bool loss = true) {
        if (_diagnostics.Count < 1000) _diagnostics.Add(ProjectDiagnostics.Create(code, loss ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Error, message, path, loss));
        else if (_diagnostics.Count == 1000) _diagnostics.Add(ProjectDiagnostics.Create("PROJECT_MPX_DIAGNOSTICS_LIMIT", OfficeDiagnosticSeverity.Error, "MPX assessment exceeded its diagnostic budget.", "/"));
    }
    private void Omission(string code, string message, string path) {
        if (_diagnostics.Count < 1000) _diagnostics.Add(ProjectDiagnostics.Create(code, OfficeDiagnosticSeverity.Warning,
            message, path, OfficeConversionLossKind.Omission));
        else if (_diagnostics.Count == 1000) _diagnostics.Add(ProjectDiagnostics.Create("PROJECT_MPX_DIAGNOSTICS_LIMIT",
            OfficeDiagnosticSeverity.Error, "MPX assessment exceeded its diagnostic budget.", "/"));
    }
    private static string Path(ProjectEntity entity, string type) => "/" + type + "[UID=" + entity.Uid + "]";
    private void Handle(string key) => _handled.Add(key);
    private void HandleTree(string path) { foreach (string key in _snapshot.Keys.Where(k => k == path || k.StartsWith(path + "/", StringComparison.Ordinal) || k.StartsWith(path + "[", StringComparison.Ordinal))) Handle(key); }
    private string Value(string path, object? value) { Handle(path); return ProjectMpxValues.Text(value); }
    private void CheckEmptyText(string path) {
        if (_snapshot.TryGetValue(path, out object? value) && value is string text && text.Length == 0)
            Diagnostic("PROJECT_MPX_TEXT_EMPTY", "MPX normalizes an explicitly empty mapped text field to an absent value.", path);
    }
    private void Record(params string?[] fields) {
        _token.ThrowIfCancellationRequested();
        string record = ProjectMpxRecords.WriteRecord(fields, _separator);
        if (record.Length > _options.MaxOutputBytes - _length) throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("MPX exceeds MaxOutputBytes.", _options.MaxOutputBytes);
        byte[] bytes = OfficeLegacySingleByteEncoding.Encode(record, _codePage); _length = checked(_length + bytes.Length);
        _output?.Write(bytes, 0, bytes.Length);
    }
    private void Build() {
        if (ProjectMpxRecords.HasAmbiguousDependencySeparator(_separator))
            throw new NotSupportedException("MPX output separators cannot be +, -, ., % or ? because they conflict with dependency lag syntax.");
        if (_document.TaskIndex.Count > 9999 || _document.Resources.Count > 9999)
            throw new NotSupportedException("MPX supports at most 9999 tasks and 9999 resources.");
        Record("MPX", "OfficeIMO", "4.0", _codePage switch { 1252 => "ANSI", 437 => "437", 850 => "850", _ => "MAC" });
        foreach (var comment in _document.MpxSource?.Comments ?? Array.Empty<string[]>()) Record(comment);
        Settings(); Calendars(); Header(); Resources(); Tasks();
        Handle("/Dependency/Count"); Handle("/Definition/Count");
        for (int i = 0; i < _document.CustomFields.Count; i++) {
            var definition = _document.CustomFields[i];
            var mapping = ProjectMpxFields.CustomMappings(true).Concat(ProjectMpxFields.CustomMappings(false)).FirstOrDefault(m => m.FieldId == definition.FieldId);
            if (mapping == null) continue;
            string path = "/Definition[" + i + "]";
            bool hasValue = mapping.IsTask
                ? _document.AllTasks.Any(item => item.CustomFields.Any(value => MpxDefines(value, mapping)))
                : _document.Resources.Any(item => item.CustomFields.Any(value => MpxDefines(value, mapping)));
            Handle(path + "/FieldId");
            if (!hasValue) {
                Omission("PROJECT_MPX_DEFINITION_LOSS", "MPX has no standalone custom-field definition record; a definition without a populated value is omitted.", path + "/FieldId");
                if (definition.FieldName == null || definition.FieldName == mapping.Name) Handle(path + "/FieldName");
            } else if (definition.FieldName == mapping.Name) Handle(path + "/FieldName");
            else if (definition.FieldName == null) {
                Handle(path + "/FieldName");
                Diagnostic("PROJECT_MPX_DEFINITION_NAME_DEFAULT", "MPX restores the canonical field name from a populated custom-field value.", path + "/FieldName");
            }
        }
        foreach (var pair in _snapshot) {
            _token.ThrowIfCancellationRequested();
            if (pair.Value != null && !_handled.Contains(pair.Key)) Omission("PROJECT_MPX_FIELD_LOSS", "This modeled value has no MPX 4.0 representation and is omitted.", pair.Key);
            else if (pair.Value is DateTime date && date.Ticks % TimeSpan.TicksPerMinute != 0)
                Diagnostic("PROJECT_MPX_DATE_PRECISION", "Qualified MPX dates require whole minutes.", pair.Key, false);
        }
        if (_document.Source?.HasOpaqueStructures == true) Omission("PROJECT_MPX_XML_CONTENT_LOSS", "Unmodeled XML elements and attributes are omitted from MPX.", "/");
        if (_document.NativeSource != null) Omission("PROJECT_MPX_NATIVE_CONTENT_LOSS", "Native presentation, macros, embedded content, signatures, and unmodeled records are omitted from MPX.", "/");
        foreach (var diagnostic in _document.MpxSource?.Unmodeled ?? Array.Empty<OfficeDiagnostic>())
            Omission("PROJECT_MPX_SOURCE_CONTENT_LOSS", diagnostic.Message + " Rewriting omits this unmodeled content.", diagnostic.Location ?? "/");
    }
    private static bool MpxDefines(ProjectCustomFieldValue value, ProjectMpxFields.CustomMapping mapping) =>
        value.FieldId == mapping.FieldId && value.Value != null && (mapping.Kind != "Text" || value.Value.Length != 0)
        && value.ValueId == null && value.ValueGuid == null;
    private void Settings() {
        var s = _document.Settings;
        // MPX has no stored threshold. A zero value is equivalent to the default on reopen.
        if (s.MultipleCriticalPaths == false) Handle("/Settings/MultipleCriticalPaths");
        if (s.CriticalSlackLimitDays == 0) Handle("/Settings/CriticalSlackLimitDays");
        if (s.CurrencyDigits > 2) throw new NotSupportedException("MPX supports at most two currency decimal digits.");
        if (s.CurrencySymbol != null && ProjectMpxValues.Empty(s.CurrencySymbol))
            Diagnostic(s.CurrencySymbol.Length == 0 ? "PROJECT_MPX_TEXT_EMPTY" : "PROJECT_MPX_TEXT_NA",
                s.CurrencySymbol.Length == 0 ? "MPX normalizes an explicitly empty currency symbol to an absent value."
                    : "MPX reserves NA as an absent-value token, so this currency symbol reopens as absent.", "/Settings/CurrencySymbol");
        Record("10", Value("/Settings/CurrencySymbol", s.CurrencySymbol), _document.MpxSource?.CurrencyPosition ?? "1", Value("/Settings/CurrencyDigits", s.CurrencyDigits), ",", ".");
        Record("11", "2", s.DefaultTaskType == null ? "" : s.DefaultTaskType == ProjectTaskType.FixedDuration ? "1" : "0", "1",
            Value("/Settings/MinutesPerDay", s.MinutesPerDay.HasValue ? s.MinutesPerDay.Value / 60m : (decimal?)null),
            Value("/Settings/MinutesPerWeek", s.MinutesPerWeek.HasValue ? s.MinutesPerWeek.Value / 60m : (decimal?)null));
        if (s.DefaultTaskType != ProjectTaskType.FixedWork) Handle("/Settings/DefaultTaskType");
        Handle("/Settings/DefaultStartTime");
        string defaultTime = "";
        if (s.DefaultStartTime.HasValue) {
            decimal time = s.DefaultStartTime.Value.Ticks / (decimal)TimeSpan.TicksPerMinute;
            if (time != decimal.Truncate(time)) throw new NotSupportedException("MPX default time is measured in whole minutes.");
            defaultTime = ProjectMpxValues.Text(time);
        }
        // Style 9 expects a weekday prefix. Rewrites emit numeric year-first dates.
        string date = _document.MpxSource?.DateFormat ?? "0";
        string bar = _document.MpxSource?.BarDateFormat ?? "0";
        if (date == "9")
            Diagnostic("PROJECT_MPX_DATE_STYLE", "Rewriting numeric dates replaces weekday-prefixed date style 9 with style 0.", "/MPX/DateFormat");
        Record("12", "2", "1", defaultTime, "/", ":", "AM", "PM", date == "9" ? "0" : date, bar);
    }
    private void Header() {
        string calendar = "Standard";
        if (_document.Calendar != null) { calendar = _calendarNames[_document.Calendar]; Handle("/Settings/Calendar"); }
        else Diagnostic("PROJECT_MPX_CALENDAR_DEFAULT", "MPX requires a project calendar and normalizes an absent calendar to Standard.", "/Settings/Calendar");
        CheckEmptyText("/Project/Name"); CheckEmptyText("/Project/Company"); CheckEmptyText("/Project/Manager");
        Record("30", Value("/Project/Name", _document.Name), Value("/Project/Company", _document.Properties.Company), Value("/Project/Manager", _document.Properties.Manager), calendar,
            Value("/Settings/StartDate", _document.Settings.StartDate), Value("/Settings/FinishDate", _document.Settings.FinishDate),
            _document.Settings.ScheduleFromStart.HasValue ? _document.Settings.ScheduleFromStart.Value ? "0" : "1" : "");
        Handle("/Settings/ScheduleFromStart");
    }
}
