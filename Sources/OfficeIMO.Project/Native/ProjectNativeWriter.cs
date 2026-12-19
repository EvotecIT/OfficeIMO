using OfficeIMO.Core.Internal;
using System.Text;

namespace OfficeIMO.Project;

/// <summary>Model changes to apply only after the native output is committed.</summary>
internal sealed class ProjectNativeSaveState {
    internal readonly Dictionary<IProjectNoteOwner, (long Revision, ProjectNativeNotes? Note)> Notes = new();
    internal readonly Dictionary<ProjectCalendarException, int> ExceptionIds = new();
    internal readonly HashSet<uint> LookupFields = new();
}

/// <summary>Plans native updates against immutable source bytes and a complete typed model inventory.</summary>
internal sealed partial class ProjectNativeWriter {
    internal const byte SyntheticProjectSummaryKind = byte.MaxValue;
    private readonly ProjectDocument _document;
    private ProjectNativeSaveState? _saveState;
    private readonly ProjectSaveOptions _options;
    private readonly CancellationToken _token;
    private readonly OfficeCompoundFile _file;
    private readonly Dictionary<uint, ProjectNativeValue> _properties;
    private readonly Dictionary<string, byte[]> _replacements = new Dictionary<string, byte[]>();
    private readonly Dictionary<string, object?> _current, _original;
    private readonly HashSet<string> _qualifiedFieldChanges = new(StringComparer.Ordinal);
    private readonly HashSet<string> _handled = new HashSet<string>(StringComparer.Ordinal);
    private readonly HashSet<string> _changes = new HashSet<string>(StringComparer.Ordinal), _changedTrees = new HashSet<string>(StringComparer.Ordinal);
    private readonly Dictionary<string, List<string>> _keys = new Dictionary<string, List<string>>(StringComparer.Ordinal);
    private readonly List<OfficeDiagnostic> _diagnostics = new List<OfficeDiagnostic>();
    private readonly bool _new, _checkingReproduction;
    private readonly ProjectNativeProfile _profile;
    private readonly bool _entityStructureChanged, _structureChanged, _projectNameChanged, _projectGuidChanged, _taskGuidsChanged, _resourceGuidsChanged, _calendarGuidsChanged, _calendarBindingsChanged;

    private ProjectNativeWriter(ProjectDocument document, ProjectSaveOptions options, CancellationToken token, bool checkingReproduction = false) {
        _checkingReproduction = checkingReproduction;
        _document = document; _options = options; _token = token; _profile = ProjectNativeProfile.ForFormat(options.Format);
        _new = checkingReproduction || document.NativeSource == null || document.NativeInfo!.Profile != _profile || document.NativeSource.CanRecalculate;
        _current = ProjectModelSnapshot.Capture(document, token, native: true);
        _original = _new ? new Dictionary<string, object?>() : document.NativeSource!.Snapshot;
        foreach (string key in _current.Keys.Concat(_original.Keys.Where(k => !_current.ContainsKey(k)))) {
            token.ThrowIfCancellationRequested(); string group = Group(key);
            if (!_keys.TryGetValue(group, out var keys)) _keys.Add(group, keys = new List<string>());
            keys.Add(key); _current.TryGetValue(key, out var current); _original.TryGetValue(key, out var original);
            if (Equals(current, original)) continue;
            _changes.Add(key);
            for (int i = 1; i < key.Length; i++) if (key[i] == '/' || key[i] == '[') _changedTrees.Add(key.Substring(0, i));
        }
        _structureChanged = _changes.Any(IsStructuralChange);
        // Lookup GUIDs identify choices, never task or resource positions.
        _entityStructureChanged = _structureChanged && _changes.Any(k =>
            !k.StartsWith("/LookupTable[", StringComparison.Ordinal) && IsStructuralChange(k));
        _projectNameChanged = _changes.Contains("/Project/Name");
        _projectGuidChanged = _changes.Contains("/Project/Guid");
        _taskGuidsChanged = _changes.Any(k => k.StartsWith("/Task[", StringComparison.Ordinal) && k.EndsWith("/Guid", StringComparison.Ordinal));
        _resourceGuidsChanged = _changes.Any(k => k.StartsWith("/Resource[", StringComparison.Ordinal) && k.EndsWith("/Guid", StringComparison.Ordinal));
        _calendarGuidsChanged = _changes.Any(k => k.StartsWith("/Calendar[", StringComparison.Ordinal) && k.EndsWith("/Guid", StringComparison.Ordinal));
        _calendarBindingsChanged = _changes.Any(k => k.EndsWith("/Calendar", StringComparison.Ordinal)
            || k.StartsWith("/Resource[", StringComparison.Ordinal) && k.EndsWith("/Uid", StringComparison.Ordinal));
        if (_new) {
            var stagingStart = new DateTime(2000, 1, 3, 8, 0, 0);
            if (document.Settings.StartDate.HasValue) {
                try { _ = ProjectNativeCreation.Date(document.Settings.StartDate.Value); stagingStart = document.Settings.StartDate.Value; }
                catch (ArgumentException) { /* WriteProperties reports the unrepresentable model value before output. */ }
            }
            _file = ProjectNativeCreation.Empty(stagingStart, options.MaxOutputBytes, token, _profile);
        }
        else {
            long maximumStreamBytes = Math.Max(1L, document.NativeInfo!.Streams.Select(stream => (long)stream.Length).DefaultIfEmpty().Max());
            long totalStreamBytes = Math.Max(1L, document.NativeInfo.Streams.Sum(stream => (long)stream.Length));
            var limits = new OfficeCompoundReadOptions(int.MaxValue, int.MaxValue, maximumStreamBytes, totalStreamBytes);
            if (!OfficeCompoundFileReader.TryRead(document.NativeSource!.Bytes, limits, token, out var file, out var error) || file == null)
                throw new InvalidDataException("Native source could not be staged: " + error);
            _file = file;
        }
        _properties = ProjectNativeProperties.Read(_file.Streams[_profile.Properties], token, _profile == ProjectNativeProfile.Mpp8);
    }

    // The marker is only a prefilter. Rebuild independently and compare every byte,
    // including unused space, before permitting structural edits on reopened plans.
    internal static bool ReproducesPlan(ProjectDocument document, CancellationToken token) {
        var source = document.NativeSource!;
        if (!source.CreatedByOfficeIMO || source.Bytes.Length > 4 * 1024 * 1024 ||
            !source.HasSyntheticSummary ||
            document.Assignments.Any(a => a.TimephasedData.Count is < 1 or > 31 || a.TimephasedData.Count(t => t.Type == ProjectTimephasedType.AssignmentRemainingWork) is < 1 or > 9 ||
                a.ActualWork?.Minutes > 0) || document.ReadDiagnostics.Any(d => d.LossKind != OfficeConversionLossKind.None)) return false;
        try {
            var options = new ProjectSaveOptions { Format = source.Info.Profile.Format(source.Info.IsTemplate), MaxOutputBytes = source.Bytes.Length };
            var writer = new ProjectNativeWriter(document, options, token, checkingReproduction: true);
            writer.Build();
            var report = new ProjectReport(document.Revision, writer._diagnostics);
            if (report.HasLoss || report.HasErrors) return false;
            var bytes = OfficeCompoundFileWriter.Rewrite(writer._file, writer._replacements,
                maxOutputBytes: options.MaxOutputBytes, cancellationToken: token);
            return source.Bytes.SequenceEqual(bytes);
        } catch (Exception ex) when (ex is InvalidDataException or OfficeLimitExceededException or InvalidOperationException or ArgumentException or OverflowException or NotSupportedException) {
            // Readable files outside the writer profile still support preservation.
            return false;
        }
    }

    internal static (ProjectReport Report, byte[]? Bytes) Plan(ProjectDocument document, ProjectSaveOptions options, bool serialize, CancellationToken token,
        ProjectNativeSaveState? saveState = null) {
        ProjectNativeWriter writer;
        try { writer = new ProjectNativeWriter(document, options, token); }
        catch (OfficeLimitExceededException exception) when (OfficeOutputLimit.Is(exception)) { return (OutputLimitReport(document), null); }
        writer._saveState = saveState;
        try {
            writer.Build();
            saveState?.LookupFields.UnionWith(writer._lookupFields.Keys);
        }
        catch (OfficeLimitExceededException exception) when (OfficeOutputLimit.Is(exception)) { writer.AddOutputLimitDiagnostic(); }
        catch (Exception ex) when (ex is ArgumentException || ex is OverflowException || ex is NotSupportedException) {
            writer.AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_VALUE_UNREPRESENTABLE", OfficeDiagnosticSeverity.Error, ex.Message, "/"));
        }
        var report = new ProjectReport(document.Revision, writer._diagnostics);
        if (report.HasErrors) return (report, null);
        byte[]? bytes = null;
        try {
            if (serialize && !(report.HasLoss && options.LossPolicy == OfficeLossPolicy.Fail))
                bytes = OfficeCompoundFileWriter.Rewrite(writer._file, writer._replacements, maxOutputBytes: options.MaxOutputBytes, cancellationToken: token);
            else _ = OfficeCompoundFileWriter.GetRewriteLength(writer._file, writer._replacements, maxOutputBytes: options.MaxOutputBytes, cancellationToken: token);
        }
        catch (OfficeLimitExceededException exception) when (OfficeOutputLimit.Is(exception)) {
            writer.AddOutputLimitDiagnostic();
            return (new ProjectReport(document.Revision, writer._diagnostics), null);
        }
        return !serialize || report.HasLoss && options.LossPolicy == OfficeLossPolicy.Fail ? (report, null) : (report, bytes);
    }

    private static ProjectReport OutputLimitReport(ProjectDocument document) => new ProjectReport(document.Revision, new[] {
        ProjectDiagnostics.Create("PROJECT_OUTPUT_LIMIT", OfficeDiagnosticSeverity.Error, "Native output exceeds MaxOutputBytes.", "/")
    });

    private void AddOutputLimitDiagnostic() => AddDiagnostic(ProjectDiagnostics.Create("PROJECT_OUTPUT_LIMIT", OfficeDiagnosticSeverity.Error,
        "Native output exceeds MaxOutputBytes.", "/"));

    private void Build() {
        ValidateIdentities();
        if (!_new && _document.NativeSource?.ExternalPredecessorUid != null &&
            (StructureChanged || _changes.Any(k => k.EndsWith("/DisplayId", StringComparison.Ordinal)))) {
            AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_EXTERNAL_STRUCTURE", OfficeDiagnosticSeverity.Error,
                "The external predecessor has a reserved native task row. Keep the structure unchanged or export Project XML.", "/Dependency"));
            return;
        }
        bool wroteQualifiedLagUpdate = TryWriteQualifiedLagUpdate();
        if (!wroteQualifiedLagUpdate) {
            WriteLookupTable(); WriteTasks(); WriteResources(); WriteAssignments(); WriteCalendars(); WriteDependencies(); WriteDefinitions(); WriteProperties();
        }
        foreach (var prior in _document.NativeSource?.UnrepresentedValues ?? Array.Empty<OfficeDiagnostic>()) {
            string location = prior.Location ?? "/";
            bool sourceLoss = prior.Code == "PROJECT_MPX_CONVERSION_LOSS" || prior.Code == "PROJECT_MPX_COMMENT_LOSS";
            bool present = location == "/" || sourceLoss || _current.ContainsKey(location) || _keys.TryGetValue(Group(location), out var keys) &&
                keys.Any(k => _current.ContainsKey(k) && (k.StartsWith(location + "/", StringComparison.Ordinal) || k.StartsWith(location + "[", StringComparison.Ordinal)));
            if (!present) Handle(location);
            else if (sourceLoss || !Changed(location) && !ChangedTree(location)) AddDiagnostic(prior);
        }
        // Project exports a newly authored MPP12 or MPP14 as ProjectExternallyEdited=0.
        // A true XML import flag has no corresponding native field.
        if (_new && _profile.HasExtendedRecords && _document.Settings.ExternallyEdited == false)
            Handle("/Settings/ExternallyEdited");
        foreach (string key in _changes) {
            _token.ThrowIfCancellationRequested();
            if (_handled.Contains(key)) continue;
            AddDiagnostic(ProjectDiagnostics.Create(_new ? "PROJECT_NATIVE_FIELD_LOSS" : "PROJECT_NATIVE_EDIT_UNSUPPORTED",
                _new ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Error,
                "This modeled value has no qualified native writer. It cannot be represented by this operation.", key,
                _new ? OfficeConversionLossKind.Omission : OfficeConversionLossKind.Failure));
        }
        bool appendedResource = !_new && StructureChanged && IsPreservingResourceAppend();
        if (!_new && !wroteQualifiedLagUpdate && !appendedResource && StructureChanged && !IsPreservingLookupAppend()) Loss("PROJECT_NATIVE_STRUCTURAL_OPAQUE", "Structural edits retain opaque presentation, calculation, and auxiliary records. References inside those records are not remapped.", "/");
        if (!_new && !wroteQualifiedLagUpdate && !appendedResource && ScheduleChanged) Loss("PROJECT_NATIVE_STORED_TOTALS", "Mapped schedule edits retain producer work/cost curves and calculated totals. Recalculate and verify them in Project.", "/");
        if (!_new && _document.NativeInfo!.HasSignatureStorage) Loss("PROJECT_NATIVE_SIGNATURE_INVALIDATED", "Changing signed native content invalidates its existing signature; the signature is not renewed.", "/");
        if (_new && !_checkingReproduction && _document.NativeSource is { CanRebuildFromModel: false } source &&
            (!source.ReproducedFromDisk || _profile != source.Info.Profile))
            Omission("PROJECT_NATIVE_GENERATION_LOSS", "Conversion creates the selected native generation from modeled values. Unmodeled source records, presentation, macros, signatures, and embedded content are omitted.", "/");
        if (_new && _document.Source != null && _document.ReadDiagnostics.Any(d => d.LossKind != OfficeConversionLossKind.None || d.Code.Contains("PRESERVED")))
            Omission("PROJECT_XML_EXTENSION_LOSS", "XML extension content has no native representation and is omitted.", "/");
    }

    private void ValidateIdentities() {
        foreach (IEnumerable<ProjectEntity> group in new IEnumerable<ProjectEntity>[] {
            _document.TaskIndex.Values, _document.ResourceIndex.Values, _document.CalendarIndex.Values, _document.AssignmentIndex.Values }) {
            var identities = new HashSet<Guid>();
            foreach (var entity in group) {
                _token.ThrowIfCancellationRequested();
                if (entity.Guid.HasValue && (entity.Guid.Value == Guid.Empty || !identities.Add(entity.Guid.Value)))
                    AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_GUID_INVALID", OfficeDiagnosticSeverity.Error,
                        "Native entity GUIDs must be nonempty and unique within their entity kind.", "/"));
            }
        }
    }
    private void Loss(string code, string message, string path) => AddDiagnostic(ProjectDiagnostics.Create(code, OfficeDiagnosticSeverity.Warning, message, path, true));
    private void Omission(string code, string message, string path) => AddDiagnostic(ProjectDiagnostics.Create(
        code, OfficeDiagnosticSeverity.Warning, message, path, OfficeConversionLossKind.Omission));
    private void AddDiagnostic(OfficeDiagnostic diagnostic) {
        if (_diagnostics.Count < 1000) _diagnostics.Add(diagnostic);
        else if (_diagnostics.Count == 1000) _diagnostics.Add(ProjectDiagnostics.Create("PROJECT_NATIVE_DIAGNOSTICS_TRUNCATED",
            OfficeDiagnosticSeverity.Error, "Native assessment exceeded its diagnostic budget; additional findings are omitted.", "/"));
    }
    private bool Changed(string key) => _changes.Contains(key);
    private static bool IsStructuralChange(string k) => k.EndsWith("/Uid", StringComparison.Ordinal) || k.EndsWith("/Guid", StringComparison.Ordinal) || k.EndsWith("/Parent", StringComparison.Ordinal) || k.EndsWith("/Position", StringComparison.Ordinal)
            || k.StartsWith("/Dependency", StringComparison.Ordinal) || k.EndsWith("/Task", StringComparison.Ordinal) || k.EndsWith("/Resource", StringComparison.Ordinal);
    private bool StructureChanged => _structureChanged;
    private bool EntityStructureChanged => _entityStructureChanged;
    private bool ScheduleChanged => _changes.Any(k => !_qualifiedFieldChanges.Contains(k) && !k.StartsWith("/Project/", StringComparison.Ordinal) && !IsPlainTaskTextEdit(k)
            && !k.EndsWith("/Name", StringComparison.Ordinal) && !k.EndsWith("/DisplayId", StringComparison.Ordinal) && !k.EndsWith("/Guid", StringComparison.Ordinal)
            && !k.EndsWith("/Initials", StringComparison.Ordinal) && !k.EndsWith("/Group", StringComparison.Ordinal) && !k.EndsWith("/EmailAddress", StringComparison.Ordinal)
            && !k.EndsWith("/Notes", StringComparison.Ordinal) && !k.EndsWith("/Wbs", StringComparison.Ordinal) && !k.EndsWith("/Contact", StringComparison.Ordinal));
    private void Handle(string key) { if (_changes.Contains(key)) _handled.Add(key); }
    private void HandleTree(string prefix) { foreach (string key in Keys(prefix)) Handle(key); }
    private bool ChangedTree(string prefix) => _changedTrees.Contains(prefix);
    private static string Group(string path) { int next = path.IndexOf('/', 1); return next < 0 ? path : path.Substring(0, next); }
    private IEnumerable<string> Keys(string prefix) {
        string group = Group(prefix);
        IEnumerable<string> candidates = _keys.TryGetValue(group, out var keys) ? keys : Enumerable.Empty<string>();
        if (group.IndexOf('[') < 0) candidates = candidates.Concat(_keys.Where(p => p.Key.StartsWith(group + "[", StringComparison.Ordinal)).SelectMany(p => p.Value));
        return candidates.Where(k => k.StartsWith(prefix + "/", StringComparison.Ordinal) || k.StartsWith(prefix + "[", StringComparison.Ordinal));
    }
    private IEnumerable<KeyValuePair<string, object?>> Original(string prefix) {
        foreach (string key in Keys(prefix)) if (_original.TryGetValue(key, out var value)) yield return new KeyValuePair<string, object?>(key, value);
    }
    private static string Path(ProjectEntity entity, string kind) => "/" + kind + "[UID=" + entity.Uid + "]";
    private IProjectNativeTableEditor Editor(string name, uint id, uint uid) => _profile == ProjectNativeProfile.Mpp8
        ? new ProjectNativeLegacy8Editor(_file, _properties, name, id, uid, _options.MaxOutputBytes, _token)
        : new ProjectNativeTableEditor(_file, _properties, name, id, uid, _options.MaxOutputBytes, _token, _profile);
    private void Identity(IProjectNativeTableEditor editor, int uid, uint id, Guid value) {
        if (_profile.HasExtendedRecords) editor.Set(uid, id, value.ToByteArray());
    }
    private void SortPosition(IProjectNativeTableEditor editor, int uid, uint id, int position) {
        if (_profile.HasExtendedRecords) editor.Set(uid, id, BitConverter.GetBytes((double)position));
    }
    private void Removed(IProjectNativeTableEditor editor, string kind, IEnumerable<int> retained, bool preserveZero = false) {
        var keep = new HashSet<int>(retained);
        foreach (int uid in editor.Uids.ToArray()) if (!keep.Contains(uid) && (!preserveZero || uid != 0)) { editor.Delete(uid); HandleTree("/" + kind + "[UID=" + uid + "]"); }
    }
    private void Field(IProjectNativeTableEditor editor, int uid, string path, string name, uint id, Kind kind = Kind.Integer,
        decimal scale = 1, uint format = 0, bool force = false, object? defaultValue = null) {
        string key = path + "/" + name;
        if (!editor.HasField(id)) {
            if (!_current.TryGetValue(key, out var absent) || absent == null) Handle(key);
            return; // The inventory reports non-null values absent from this generation's map.
        }
        Handle(key);
        if (!force && !Changed(key)) return;
        _current.TryGetValue(key, out var value);
        value ??= defaultValue;
        if (value == null) {
            if (kind == Kind.Guid) AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_GUID_REQUIRED", OfficeDiagnosticSeverity.Error, "An existing native relationship identity cannot be cleared.", key));
            else editor.Set(uid, id, null);
            return;
        }
        try {
            switch (kind) {
                case Kind.Integer: editor.Integer(uid, id, Convert.ToInt32(value, System.Globalization.CultureInfo.InvariantCulture)); break;
                case Kind.Text: editor.Set(uid, id, Text((string)value)); break;
                case Kind.Date: editor.Set(uid, id, BitConverter.GetBytes(ProjectNativeCreation.Date((DateTime)value))); break;
                case Kind.Boolean: editor.Set(uid, id, new byte[] { (bool)value ? (byte)1 : (byte)0 }); break;
                case Kind.Guid: editor.Set(uid, id, ((Guid)value).ToByteArray()); break;
                case Kind.Number: editor.Set(uid, id, Number((decimal)value * scale)); break;
                case Kind.ScaledInteger: editor.Integer(uid, id, Exact((decimal)value * scale)); break;
                case Kind.Work: editor.Set(uid, id, Number(((ProjectWork)value).ScaledMinutes(1000))); break;
                case Kind.Units: editor.Set(uid, id, Number(((ProjectUnits)value).Value * 10000)); break;
                case Kind.Duration:
                    var duration = (ProjectDuration)value;
                    editor.Integer(uid, id, Exact(ScaledMinutes(duration, 10)));
                    if (format != 0) editor.Integer(uid, format, DurationFormat(duration)); break;
            }
        } catch (Exception ex) when (ex is OverflowException || ex is ArgumentException || ex is NotSupportedException) {
            AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_VALUE_UNREPRESENTABLE", OfficeDiagnosticSeverity.Error, ex.Message, key));
        }
    }
    private byte[] Text(string value) {
        if (value.IndexOf('\0') >= 0) throw new ArgumentException("Native strings cannot contain embedded NUL characters.");
        if (((long)value.Length + 1) * 2 > _options.MaxOutputBytes)
            throw OfficeOutputLimit.Create("Native text exceeds the output byte budget.");
        return new UnicodeEncoding(false, false, true).GetBytes(value + "\0");
    }
    private static int Exact(decimal value) { if (decimal.Truncate(value) != value) throw new ArgumentException("Native integer precision would truncate this value."); return checked((int)value); }
    private static byte[] Number(decimal value) {
        double encoded = (double)value;
        if (OfficeDecimalConversion.FromDouble(encoded) != value) throw new ArgumentException("Native floating-point precision would change this value.");
        return BitConverter.GetBytes(encoded);
    }
    private decimal Minutes(ProjectDuration duration) => ProjectTimeUnits.Minutes(duration, _document.Settings);
    private decimal ScaledMinutes(ProjectDuration duration, decimal scale) => ProjectTimeUnits.ScaledMinutes(duration, _document.Settings, scale);
    private static int DurationFormat(ProjectDuration duration) => 3 + (int)duration.Unit * 2 + (duration.IsElapsed ? 1 : 0) + (duration.IsEstimated ? 32 : 0);
    private Guid EntityGuid(ProjectEntity entity, byte kind) {
        if (entity.Guid.HasValue) return entity.Guid.Value;
        return NativeGuid(entity.Uid, kind);
    }
    private Guid NativeGuid(int uid, byte kind) => DeriveNativeGuid(_document.NativeIdentity, uid, kind);
    private Guid SyntheticProjectSummaryGuid() => DeriveNativeGuid(_document.Guid ?? _document.NativeIdentity, 0, SyntheticProjectSummaryKind);
    internal static Guid DeriveNativeGuid(Guid identity, int uid, byte kind) {
        using var hash = System.Security.Cryptography.SHA256.Create();
        // The public project GUID is editable; implicit entity identities must survive those edits.
        byte[] seed = new byte[21]; Buffer.BlockCopy(identity.ToByteArray(), 0, seed, 0, 16);
        Buffer.BlockCopy(BitConverter.GetBytes(uid), 0, seed, 16, 4); seed[20] = kind;
        byte[] digest = hash.ComputeHash(seed); var result = new byte[16]; Buffer.BlockCopy(digest, 0, result, 0, 16); return new Guid(result);
    }
    private enum Kind { Integer, Text, Date, Boolean, Guid, Number, ScaledInteger, Work, Units, Duration }
}
