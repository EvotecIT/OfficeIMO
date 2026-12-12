using System.Globalization;
using System.Xml;

namespace OfficeIMO.Project;

internal sealed partial class ProjectNativeWriter {
    private bool _wroteLookupTable;
    private bool LookupIdentityChanged => ChangedTree("/Definition") || (ChangedTree("/OutlineCode") && !_wroteLookupTable);

    private void WriteLookupTable() {
        if (_new || _profile != ProjectNativeProfile.Mpp14 || !ChangedTree("/OutlineCode") ||
            ChangedTree("/Definition") || _document.NativeSource!.LookupFields.Count != 1 ||
            _document.OutlineCodes.Count != 1) return;
        var table = _document.OutlineCodes[0];
        var edits = new Dictionary<string, (int Id, uint Field, string Text)>(StringComparer.Ordinal);
        var labels = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < table.Values.Count; i++) {
            _token.ThrowIfCancellationRequested();
            var row = table.Values[i];
            if (row.ValueId is not int id || string.IsNullOrWhiteSpace(row.Value) || !labels.Add(row.Value!.Trim())) return;
            string path = "/OutlineCode[0]/Value[" + i.ToString(CultureInfo.InvariantCulture) + "]";
            if (Changed(path + "/Value") && row.Value is { Length: > 0 and <= 255 } label)
                edits.Add(path + "/Value", (id, 0x16400016, label));
            if (Changed(path + "/Description") && row.Description is { Length: > 0 and <= 255 } description)
                edits.Add(path + "/Description", (id, 0x16400008, description));
        }
        // Keep the entire imported directory, identity and mask intact.
        if (edits.Count == 0 || edits.Values.Any(e => e.Text.Any(char.IsControl)) ||
            _changes.Any(k => k.StartsWith("/OutlineCode", StringComparison.Ordinal) && !edits.ContainsKey(k))) return;
        using var editor = Editor("OutlCode", 0x19, 0x16400000);
        foreach (var edit in edits) {
            editor.Set(edit.Value.Id, edit.Value.Field, Text(edit.Value.Text));
            Handle(edit.Key);
            _qualifiedFieldChanges.Add(edit.Key);
        }
        editor.Export(_replacements);
        _wroteLookupTable = true;
    }

    private bool IsPlainTaskTextEdit(string key) {
        if (_new || _profile != ProjectNativeProfile.Mpp14 ||
            !key.StartsWith("/Task[", StringComparison.Ordinal) || !key.EndsWith("/Value", StringComparison.Ordinal) ||
            key.IndexOf("/Custom[", StringComparison.Ordinal) < 0 ||
            !_original.TryGetValue(key, out var before) || before is not string ||
            !_current.TryGetValue(key, out var after) || after is not string) return false;
        string path = key.Substring(0, key.Length - "/Value".Length);
        return !Changed(path + "/FieldId") && _original.TryGetValue(path + "/FieldId", out var id) &&
            ProjectCustomFieldIdentity.IsTaskText(id as string) &&
            (!_original.TryGetValue(path + "/ValueId", out var lookup) || lookup == null) &&
            (!_original.TryGetValue(path + "/ValueGuid", out var guid) || guid == null);
    }

    private void WriteCustomFields(IProjectNativeTableEditor editor, int uid, string parent, ProjectCollection<ProjectCustomFieldValue> values, bool task) {
        string prefix = parent + "/Custom";
        bool current = true;
        if (!_new && _profile == ProjectNativeProfile.Mpp14 && (Changed(parent + "/Name") || ChangedTree(prefix))) {
            foreach (var stored in values) {
                if (!_document.CustomFields.Any(d => d.Formula != null && d.FieldId == stored.FieldId) ||
                    _document.IsAppliedFormulaValue(stored)) continue;
                current = false;
                Loss("PROJECT_NATIVE_FORMULA_CACHE", "This edit can leave stored formula results stale. Calculate and apply custom fields after the final edit.", parent);
                break;
            }
        }
        if (!ChangedTree(prefix)) return;
        Handle(prefix + "/Count");
        var catalog = task ? ProjectCustomFieldIdentity.TaskFields : ProjectCustomFieldIdentity.ResourceFields;
        var written = new HashSet<uint>();
        bool legacyTask = task && _profile == ProjectNativeProfile.Mpp8;
        bool initializedFlags = false;
        var retained = new HashSet<string>(values.Where(v => v.FieldId != null).Select(v => v.FieldId!));
        foreach (var old in Original(prefix).Where(p => p.Key.EndsWith("/FieldId", StringComparison.Ordinal))) {
            if (!(old.Value is string oldId) || retained.Contains(oldId) || !uint.TryParse(oldId, out uint id) || !catalog.Any(f => f.Id == id)) continue;
            if (!_new && _document.CustomFields.Any(d => d.FieldId == oldId && d.Formula != null)) {
                AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_FORMULA_CACHE", OfficeDiagnosticSeverity.Error,
                    "Removing a stored formula result independently of its definition is unsupported.", prefix));
                continue;
            }
            if (task && current && uid > 0 && !_new && _profile == ProjectNativeProfile.Mpp14 &&
                _document.NativeSource!.LookupFields.Contains(id) && ProjectCustomFieldIdentity.IsTaskText(oldId) &&
                !LookupIdentityChanged) {
                string removed = old.Key.Substring(0, old.Key.Length - "/FieldId".Length);
                if (_original.TryGetValue(removed + "/ValueGuid", out var previous) && previous is string)
                    QualifyLookupChange(prefix, removed);
            }
            if (legacyTask && catalog.Any(f => f.Id == id && f.Kind == "Flag"))
                Loss("PROJECT_NATIVE_LEGACY_FLAG", "Independent readers can misread sparse flags on edited Project 98 tasks.", prefix);
            editor.Set(uid, id, null);
        }
        for (int index = 0; index < values.Count; index++) {
            _token.ThrowIfCancellationRequested(); var value = values[index]; string path = ProjectModelSnapshot.NativeCustomPath(prefix, value, index);
            if (!uint.TryParse(value.FieldId, NumberStyles.None, CultureInfo.InvariantCulture, out uint id)) continue;
            var field = catalog.FirstOrDefault(f => f.Id == id); if (field == null) continue;
            if (!written.Add(id)) { AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_CUSTOM_DUPLICATE", OfficeDiagnosticSeverity.Error, "A native scalar custom field can have only one value per entity.", path)); continue; }
            if (!_new && _document.NativeSource!.LookupFields.Contains(id)) {
                if (ChangedTree(path) && editor is ProjectNativeTableEditor modern)
                    WriteLookupSelection(modern, uid, id, prefix, path, value, task && current && field.Kind == "Text");
                continue;
            }
            if (value.ValueId != null || value.ValueGuid != null) continue;
            if (!_new && ChangedTree(path) && _document.CustomFields.Any(d => d.FieldId == value.FieldId && d.Formula != null)) {
                if (_profile != ProjectNativeProfile.Mpp14 || !_document.IsAppliedFormulaValue(value)) continue;
                // The reserved unassigned resource has default flag bits but no other
                // values on that row until the first recalculation after reopening.
                bool reserved = !task && uid == 0 && (!Changed(path + "/FieldId") || !_original.ContainsKey(path + "/FieldId")) &&
                    field.Kind is "Text" or "Number" or "Flag";
                bool resourceText = !task && field.Kind == "Text" && !Changed(path + "/FieldId") &&
                    _original.TryGetValue(path + "/Value", out var previous) && previous is string;
                if (!reserved && !resourceText && !(task && field.Kind == "Text" && IsPlainTaskTextEdit(path + "/Value"))) continue;
                _qualifiedFieldChanges.Add(path + "/Value");
                if (reserved) _qualifiedFieldChanges.Add(path + "/FieldId");
            }
            Handle(path + "/FieldId"); Handle(path + "/Value");
            if (!ChangedTree(path)) continue;
            try {
                if (value.Value == null) {
                    if (legacyTask && field.Kind == "Flag" && !_new)
                        Loss("PROJECT_NATIVE_LEGACY_FLAG", "Independent readers can misread sparse flags on edited Project 98 tasks.", path);
                    editor.Set(uid, id, null);
                }
                else switch (field.Kind) {
                    case "Text": editor.Set(uid, id, Text(value.Value)); break;
                    case "Flag":
                        if (value.Value != "0" && value.Value != "1") throw new FormatException("Custom flags require 0 or 1.");
                        if (legacyTask) {
                            if (_new && !initializedFlags) {
                                // Project 98 stores presence for the complete twenty-flag block,
                                // including false defaults. Keep imported presence maps intact.
                                foreach (var flag in catalog)
                                    if (flag.Kind == "Flag") editor.Set(uid, flag.Id, new byte[] { 0 });
                                initializedFlags = true;
                            }
                            if (!_new || field.Number == 20 || value.Value == "0")
                                Loss("PROJECT_NATIVE_LEGACY_FLAG", "Project 98 readers can omit Flag20, explicit false defaults and edits to sparse flag records.", path);
                        }
                        editor.Set(uid, id, new byte[] { value.Value == "1" ? (byte)1 : (byte)0 }); break;
                    case "Number": case "Cost": editor.Set(uid, id, Number(decimal.Parse(value.Value, NumberStyles.Float, CultureInfo.InvariantCulture))); break;
                    case "Date": editor.Set(uid, id, BitConverter.GetBytes(ProjectNativeCreation.Date(XmlConvert.ToDateTime(value.Value, XmlDateTimeSerializationMode.RoundtripKind)))); break;
                    case "Duration":
                        editor.Integer(uid, id, Exact(XmlConvert.ToTimeSpan(value.Value).Ticks / (decimal)(TimeSpan.TicksPerMinute / 10)));
                        if (field.DurationFormat != 0) {
                            if (!value.DurationFormat.HasValue) Loss("PROJECT_NATIVE_CUSTOM_DURATION_DEFAULT",
                                "Native output requires a custom duration format and normalizes an absent format to days.", path + "/DurationFormat");
                            int format = value.DurationFormat ?? 7;
                            int unit = format & ~32;
                            if (unit < 3 || unit > 12) throw new FormatException("Custom duration format must be a qualified working or elapsed unit.");
                            editor.Integer(uid, field.DurationFormat, format); Handle(path + "/DurationFormat");
                        }
                        break;
                }
            } catch (Exception ex) when (ex is FormatException || ex is OverflowException || ex is ArgumentException || ex is NotSupportedException) {
                AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_CUSTOM_VALUE", OfficeDiagnosticSeverity.Error, ex.Message, path));
            }
        }
        if (!task && uid == 0 && (!_original.TryGetValue(prefix + "/Count", out var previousCount) ||
            previousCount is int oldCount && oldCount < values.Count) &&
            values.Count > 0 && values.All(v => _document.IsAppliedFormulaValue(v)))
            _qualifiedFieldChanges.Add(prefix + "/Count");
        foreach (var old in Original(prefix).Where(p => !_current.ContainsKey(p.Key))) Handle(old.Key);
    }

    private void WriteLookupSelection(ProjectNativeTableEditor editor, int uid, uint id, string prefix, string path, ProjectCustomFieldValue value, bool qualified) {
        if (LookupIdentityChanged ||
            !Guid.TryParse(value.ValueGuid, out var guid) ||
            !int.TryParse(value.ValueId, NumberStyles.None, CultureInfo.InvariantCulture, out int index)) return;
        var definition = _document.CustomFields.SingleOrDefault(f => f.FieldId == value.FieldId);
        if (definition?.LookupTableGuid == null) return;
        var table = _document.GetCustomFieldLookupTable(definition);
        if (table == null || !table.Values.Any(v => v.ValueId == index && v.Value == value.Value &&
            Guid.TryParse(v.Guid, out var key) && key == guid)) return;

        byte[] bytes;
        if (editor.SourceValue(uid, id) is ProjectNativeValue source) {
            if (Changed(path + "/FieldId") || source.Length != 26 || source.UInt16() != 0x701 ||
                !_original.TryGetValue(path + "/ValueGuid", out var previous) ||
                !Guid.TryParse(previous as string, out var oldGuid) || oldGuid != new Guid(source.Slice(6, 16).Copy())) return;
            bytes = source.Copy();
        } else {
            if (_profile != ProjectNativeProfile.Mpp14 || uid <= 0 || !ProjectCustomFieldIdentity.IsTaskText(value.FieldId) || !editor.Contains(uid) ||
                _original.ContainsKey(path + "/FieldId")) return;
            bytes = new byte[26];
            bytes[0] = 1;
            bytes[1] = 7;
            Handle(path + "/FieldId");
        }
        BitConverter.GetBytes(index).CopyTo(bytes, 2);
        guid.ToByteArray().CopyTo(bytes, 6);
        editor.Set(uid, id, bytes);
        Handle(path + "/Value");
        Handle(path + "/ValueId");
        Handle(path + "/ValueGuid");
        if (qualified && _profile == ProjectNativeProfile.Mpp14) QualifyLookupChange(prefix, path);
    }

    private void QualifyLookupChange(string prefix, string path) {
        _qualifiedFieldChanges.Add(prefix + "/Count");
        _qualifiedFieldChanges.Add(path + "/FieldId");
        _qualifiedFieldChanges.Add(path + "/Value");
        _qualifiedFieldChanges.Add(path + "/ValueId");
        _qualifiedFieldChanges.Add(path + "/ValueGuid");
    }
}
