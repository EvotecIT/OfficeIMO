namespace OfficeIMO.Project;

internal sealed partial class ProjectNativeWriter {
    private void WriteDefinitions() {
        bool definitionsChanged = ChangedTree("/Definition");
        if (!_new && _profile == ProjectNativeProfile.Mpp14 && definitionsChanged &&
            _changes.Where(k => k.StartsWith("/Definition[", StringComparison.Ordinal))
                .All(k => k.EndsWith("/Formula", StringComparison.Ordinal)) && !Changed("/Definition/Count"))
            return; // Formula records live in the project properties, separate from aliases.
        bool customValuesChanged = _changes.Any(key =>
            (key.StartsWith("/Task[", StringComparison.Ordinal) || key.StartsWith("/Resource[", StringComparison.Ordinal))
            && key.IndexOf("/Custom[", StringComparison.Ordinal) >= 0);
        if (!definitionsChanged && !customValuesChanged) return;
        if (!definitionsChanged) {
            if (_profile != ProjectNativeProfile.Mpp8) ReportDefinitionNameNormalizations();
            return;
        }
        Handle("/Definition/Count");
        if (_profile == ProjectNativeProfile.Mpp8) {
            for (int index = 0; index < _document.CustomFields.Count; index++) {
                _token.ThrowIfCancellationRequested(); var definition = _document.CustomFields[index]; string path = "/Definition[" + index + "]";
                if (!uint.TryParse(definition.FieldId, out uint id)) continue;
                var field = ProjectCustomFieldIdentity.TaskFields.Concat(ProjectCustomFieldIdentity.ResourceFields).FirstOrDefault(f => f.Id == id);
                if (field == null) continue;
                Handle(path + "/FieldId");
                if (definition.FieldName == null || definition.FieldName == field.Name) Handle(path + "/FieldName");
                Omission("PROJECT_NATIVE_DEFINITION_LOSS", "Project 98 custom-field definitions have no qualified definition record and are omitted.", path + "/FieldId");
                if (definition.Alias != null && Changed(path + "/Alias")) {
                    Handle(path + "/Alias");
                    Omission("PROJECT_NATIVE_ALIAS_LOSS", "Project 98 custom-field values are retained, but aliases have no qualified encoding and are omitted.", path + "/Alias");
                }
            }
            return;
        }
        foreach (bool task in new[] { true, false }) {
            var catalog = task ? ProjectCustomFieldIdentity.TaskFields : ProjectCustomFieldIdentity.ResourceFields;
            if (_new && !_document.CustomFields.Any(d => uint.TryParse(d.FieldId, out uint id) && catalog.Any(f => f.Id == id))) continue;
            string stream = _profile.DataRoot + "/TBknd" + (task ? "Task" : "Rsc") + "/Props";
            _file.Streams.TryGetValue(stream, out var source);
            var props = source == null ? new ProjectNativePropertySet() : new ProjectNativePropertySet(source, _token);
            var records = new Dictionary<uint, byte[]>(); byte[] trailer;
            if (source != null && ProjectNativeProperties.Read(source, _token).TryGetValue(0x04400001, out var data)) {
                int end = checked(data.Int32() + 4), count = data.Int32(8);
                if (end != 12 + count * 112 || end > data.Length || data.Int32() != data.Int32(4)) throw new InvalidDataException("Unqualified native alias envelope.");
                for (int i = 0; i < count; i++) records.Add(data.UInt32(12 + i * 112), data.Slice(12 + i * 112, 112).Copy());
                trailer = data.Slice(end, data.Length - end).Copy();
            } else {
                // Legacy field metadata has three length/count envelopes. MPP14
                // ends after two envelopes and an eight-byte empty definition header.
                trailer = new byte[_profile == ProjectNativeProfile.Mpp14 ? 32 : 36];
                Put(trailer, 0, 8); Put(trailer, 4, 8); Put(trailer, 12, 8); Put(trailer, 16, 8);
                if (_profile != ProjectNativeProfile.Mpp14) { Put(trailer, 24, 8); Put(trailer, 28, 8); }
            }
            var retained = new HashSet<string>(_document.CustomFields.Where(d => d.FieldId != null).Select(d => d.FieldId!));
            foreach (var old in Original("/Definition").Where(p => p.Key.EndsWith("/FieldId", StringComparison.Ordinal))) {
                if (!(old.Value is string text) || retained.Contains(text) || !uint.TryParse(text, out uint id) || !catalog.Any(f => f.Id == id)) continue;
                records.Remove(id);
                string path = old.Key.Substring(0, old.Key.LastIndexOf('/')); Handle(path + "/FieldId"); Handle(path + "/Alias"); Handle(path + "/FieldName");
            }
            for (int index = 0; index < _document.CustomFields.Count; index++) {
                _token.ThrowIfCancellationRequested(); var definition = _document.CustomFields[index];
                if (!uint.TryParse(definition.FieldId, out uint id)) continue;
                var field = catalog.FirstOrDefault(f => f.Id == id); if (field == null) continue;
                string path = "/Definition[" + index + "]";
                Handle(path + "/FieldId");
                bool hasValue = HasCustomValue(task, definition.FieldId);
                if (definition.FieldName == null || definition.FieldName == field.Name) {
                    Handle(path + "/FieldName");
                    string? restoredName = hasValue ? field.Name : null;
                    if (definition.FieldName != restoredName)
                        Loss("PROJECT_NATIVE_DEFINITION_NAME_DEFAULT", hasValue
                            ? "Native custom-field values restore an absent definition name to the canonical field name."
                            : "Native custom-field definitions without values do not retain their canonical field name.", path + "/FieldName");
                }
                Handle(path + "/Alias");
                if (!Changed(path + "/Alias") && !Changed(path + "/FieldId")) continue;
                if (definition.Alias != null && definition.Alias.Length == 0)
                    Loss("PROJECT_NATIVE_ALIAS_EMPTY", "Native output normalizes an explicitly empty custom-field alias to an absent alias.", path + "/Alias");
                byte[] alias;
                try { alias = Text(definition.Alias ?? string.Empty); }
                catch (ArgumentException ex) { AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_ALIAS_VALUE", OfficeDiagnosticSeverity.Error, ex.Message, path)); continue; }
                if (alias.Length > 104) { AddDiagnostic(ProjectDiagnostics.Create("PROJECT_NATIVE_ALIAS_LENGTH", OfficeDiagnosticSeverity.Error, "Native aliases allow at most 51 UTF-16 code units.", path)); continue; }
                if (!records.TryGetValue(id, out var record)) { record = new byte[112]; Put(record, 0, unchecked((int)id)); Put(record, 4, 16); records.Add(id, record); }
                Array.Clear(record, 8, 104); Buffer.BlockCopy(alias, 0, record, 8, alias.Length);
            }
            using var buffer = new OfficeIMO.Core.Internal.OfficeBoundedMemoryStream(_options.MaxOutputBytes); using var writer = new BinaryWriter(buffer);
            writer.Write(checked(8 + records.Count * 112)); writer.Write(checked(8 + records.Count * 112)); writer.Write(records.Count);
            foreach (var record in records.Values) { _token.ThrowIfCancellationRequested(); writer.Write(record); }
            writer.Write(trailer); props.Set(0x04400001, 0, buffer.ToArray());
            if (source == null && task) props.Set(0x04400000, 2, new byte[2]);
            _replacements[stream] = props.Serialize(_options.MaxOutputBytes, _token);
        }
        if (!_new) Loss("PROJECT_NATIVE_CUSTOM_REFERENCES", "Aliases are updated, but references inside opaque custom-field formulas and lookup metadata are not rewritten.", "/Definition");
    }
    private bool HasCustomValue(bool task, string? fieldId) => task
        ? _document.AllTasks.Any(item => item.CustomFields.Any(value => value.FieldId == fieldId && value.Value != null && value.ValueId == null && value.ValueGuid == null))
        : _document.Resources.Any(item => item.CustomFields.Any(value => value.FieldId == fieldId && value.Value != null && value.ValueId == null && value.ValueGuid == null));
    private void ReportDefinitionNameNormalizations() {
        for (int index = 0; index < _document.CustomFields.Count; index++) {
            _token.ThrowIfCancellationRequested(); var definition = _document.CustomFields[index];
            if (!uint.TryParse(definition.FieldId, out uint id)) continue;
            bool task = ProjectCustomFieldIdentity.TaskFields.Any(field => field.Id == id);
            var catalog = task ? ProjectCustomFieldIdentity.TaskFields : ProjectCustomFieldIdentity.ResourceFields;
            var field = catalog.FirstOrDefault(item => item.Id == id); if (field == null) continue;
            if (_document.NativeSource?.LookupFields.Contains(id) == true) continue;
            string? restoredName = HasCustomValue(task, definition.FieldId) ? field.Name : null;
            if ((definition.FieldName == null || definition.FieldName == field.Name) && definition.FieldName != restoredName)
                Loss("PROJECT_NATIVE_DEFINITION_NAME_DEFAULT", restoredName == null
                    ? "Native custom-field definitions without values do not retain their canonical field name."
                    : "Native custom-field values restore an absent definition name to the canonical field name.",
                    "/Definition[" + index + "]/FieldName");
        }
    }
}
