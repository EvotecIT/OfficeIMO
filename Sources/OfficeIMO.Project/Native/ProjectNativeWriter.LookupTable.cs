using System.Globalization;

namespace OfficeIMO.Project;

internal sealed partial class ProjectNativeWriter {
    private bool _wroteLookupTable;
    private bool LookupIdentityChanged => ChangedTree("/Definition") || (ChangedTree("/OutlineCode") && !_wroteLookupTable);

    private void WriteLookupTable() {
        if (_new) {
            if (_profile == ProjectNativeProfile.Mpp14) CreateLookupTable();
            return;
        }
        if (_profile != ProjectNativeProfile.Mpp14 || !ChangedTree("/OutlineCode") ||
            ChangedTree("/Definition") || Changed("/OutlineCode/Count") || _document.OutlineCodes.Count == 0 ||
            _document.NativeSource!.LookupFields.Count != _document.OutlineCodes.Count) return;
        if (LookupCountChanged) {
            AppendLookupValues();
            return;
        }
        var edits = new Dictionary<string, (int Id, uint Field, string Text)>(StringComparer.Ordinal);
        for (int index = 0; index < _document.OutlineCodes.Count; index++) {
            var table = _document.OutlineCodes[index];
            string prefix = LookupPath(index) + "Value[";
            var labels = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < table.Values.Count; i++) {
                _token.ThrowIfCancellationRequested();
                var row = table.Values[i];
                if (row.ValueId is not int id || string.IsNullOrWhiteSpace(row.Value) || !labels.Add(row.Value!.Trim())) return;
                string path = prefix + i.ToString(CultureInfo.InvariantCulture) + "]";
                if (Changed(path + "/Value") && row.Value is { Length: > 0 and <= 255 } label)
                    edits.Add(path + "/Value", (id, 0x16400016, label));
                if (Changed(path + "/Description") && row.Description is { Length: > 0 and <= 255 } description)
                    edits.Add(path + "/Description", (id, 0x16400008, description));
            }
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

    private static string LookupPath(int index) => "/OutlineCode[" + index.ToString(CultureInfo.InvariantCulture) + "]/";
    private bool LookupCountChanged => _changes.Any(k => k.StartsWith("/OutlineCode[", StringComparison.Ordinal) &&
        k.EndsWith("/Value/Count", StringComparison.Ordinal));

    private void AppendLookupValues() {
        int originalRows = 0;
        var allowed = new HashSet<string>(StringComparer.Ordinal);
        if (_new) allowed.Add("/OutlineCode/Count");
        var rows = new SortedDictionary<int, (ProjectOutlineCodeLookupValue Row, Guid Owner, int Position)>();
        var identities = new HashSet<Guid> { Guid.Empty, DefaultLookupOwner };
        for (int index = 0; index < _document.OutlineCodes.Count; index++) {
            var table = _document.OutlineCodes[index];
            string prefix = LookupPath(index);
            int first = 0;
            if (!_new) {
                if (!_original.TryGetValue(prefix + "Value/Count", out var count) || count is not int originalCount || originalCount < 1) return;
                first = originalCount;
                originalRows = checked(originalRows + first);
            }
            if (table.Values.Count < first || table.Values.Count == 0 || !Guid.TryParse(table.Guid, out var owner) || !identities.Add(owner)) return;

            if (_new) {
                foreach (string field in new[] { "Guid", "LeafOnly", "AllLevelsRequired", "OnlyTableValuesAllowed",
                    "Mask/Count", "Mask[0]/Level", "Mask[0]/Length", "Mask[0]/Type", "Mask[0]/Separator" })
                    allowed.Add(prefix + field);
            }
            allowed.Add(prefix + "Value/Count");
            var labels = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int previousId = 0;
            for (int i = 0; i < table.Values.Count; i++) {
                _token.ThrowIfCancellationRequested();
                var row = table.Values[i];
                if (row.ValueId is not int id || id <= previousId || rows.ContainsKey(id) ||
                    !Guid.TryParse(row.Guid, out var guid) || !identities.Add(guid) ||
                    string.IsNullOrWhiteSpace(row.Value) || !labels.Add(row.Value!.Trim())) return;
                previousId = id;
                if (i < first) continue;
                if (row.Type != 21 || row.ParentValueId != 0 || row.Value.Length > 255 || row.Value.Any(char.IsControl) ||
                    row.Description is { Length: 0 or > 255 } || row.Description?.Any(char.IsControl) == true) return;
                rows.Add(id, (row, owner, i + 1));
                string path = prefix + "Value[" + i.ToString(CultureInfo.InvariantCulture) + "]/";
                foreach (string field in new[] { "ValueId", "Guid", "ParentValueId", "Type", "Value", "Description" })
                    allowed.Add(path + field);
            }
        }
        if (rows.Count == 0 || rows.Keys.First() != originalRows + 1 || rows.Keys.Last() != originalRows + rows.Count) return;
        if (_changes.Any(k => k.StartsWith("/OutlineCode", StringComparison.Ordinal) && !allowed.Contains(k))) return;
        using var editor = Editor("OutlCode", 0x19, 0x16400000);
        if (_new) {
            for (int i = 0; i < 3; i++) editor.AddReserved(i);
            editor.Add(0);
            editor.Integer(0, 0x16400000, 0);
            editor.Integer(0, 0x16400001, 0);
            editor.Integer(0, 0x1640000b, 0);
            editor.Integer(0, 0x1640000d, -1);
            editor.Set(0, 0x16400013, NativeGuid(0, 8).ToByteArray());
            editor.Integer(0, 0x16400015, 0);
            editor.Set(0, 0x16400017, new byte[8]);
            editor.Set(0, 0x16400019, DefaultLookupOwner.ToByteArray());
        }
        if (!editor.Contains(0) || editor.Uids.Count() != originalRows + 1 || editor.Uids.Any(id => id < 0 || id > originalRows)) return;
        foreach (var item in rows) {
            _token.ThrowIfCancellationRequested();
            int id = item.Key;
            var row = item.Value.Row;
            editor.Add(id);
            editor.Integer(id, 0x16400000, id);
            editor.Integer(id, 0x16400001, id);
            editor.Integer(id, 0x1640000b, 1);
            editor.Integer(id, 0x1640000d, 0);
            editor.Set(id, 0x16400013, Guid.Parse(row.Guid!).ToByteArray());
            editor.Integer(id, 0x16400015, 21);
            editor.Set(id, 0x16400016, Text(row.Value!));
            editor.Set(id, 0x16400017, BitConverter.GetBytes((double)item.Value.Position));
            editor.Set(id, 0x16400019, item.Value.Owner.ToByteArray());
            if (row.Description != null) editor.Set(id, 0x16400008, Text(row.Description));
        }
        editor.Export(_replacements);
        foreach (string key in allowed) {
            Handle(key);
            _qualifiedFieldChanges.Add(key);
        }
        _wroteLookupTable = true;
    }

    private bool IsPreservingLookupAppend() {
        if (!_wroteLookupTable || !LookupCountChanged || !_changes.All(_qualifiedFieldChanges.Contains) ||
            _options.Format != ProjectFileFormat.Mpp14 || _document.NativeInfo!.IsTemplate ||
            _document.NativeInfo.HasSignatureStorage || _document.NativeInfo.HasEmbeddedContent ||
            _document.NativeInfo.ProducerVersion is not ("16,0,20625,20206" or "16,0,20326,20144") ||
            _document.NativeInfo.Streams.Any(s => s.Content != ProjectNativeContent.None) ||
            _document.NativeSource!.HasOpaqueSubprojects || ProjectNativeSchedulingProfile.HasSubprojects(_properties)) return false;
        string prefix = _profile.DataRoot + "/TBkndOutlCode/";
        foreach (var stream in _replacements) {
            if (!stream.Key.StartsWith(prefix, StringComparison.Ordinal)) continue;
            if (!_file.Streams.TryGetValue(stream.Key, out var original) ||
                !PreservesTablePrefix(stream.Key, original, stream.Value)) return false;
        }
        return true;
    }
}
