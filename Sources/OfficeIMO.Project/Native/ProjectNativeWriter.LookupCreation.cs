namespace OfficeIMO.Project;

internal sealed partial class ProjectNativeWriter {
    private static readonly Guid DefaultLookupOwner = new Guid("a0cb8b7e-2a8c-436d-0000-0000000000ff");
    private readonly SortedDictionary<uint, (uint Assignment, Guid Owner)> _lookupFields = new();

    private void CreateLookupTable() {
        if (_document.OutlineCodes.Count is < 1 or > 30) return;
        var owners = new HashSet<Guid>();
        foreach (var table in _document.OutlineCodes) {
            if (!Guid.TryParse(table.Guid, out var guid) || !owners.Add(guid) ||
                table.LeafOnly != false || table.AllLevelsRequired != false || table.OnlyTableValuesAllowed != true ||
                table.Masks.Count != 1 || table.Masks[0] is not { Type: 3, Level: 1, Length: 0, Separator: "." }) return;
        }
        var entries = new List<(int Index, ProjectCustomFieldIdentity Field, Guid Owner)>();
        for (int i = 0; i < _document.CustomFields.Count; i++) {
            _token.ThrowIfCancellationRequested();
            var candidate = _document.CustomFields[i];
            if (candidate.LookupTableGuid == null) continue;
            if (!Guid.TryParse(candidate.LookupTableGuid, out var owner) || !owners.Remove(owner) ||
                candidate.Formula != null || !uint.TryParse(candidate.FieldId, out uint id)) return;
            var field = ProjectCustomFieldIdentity.TaskFields.SingleOrDefault(f => f.Id == id && f.Kind == "Text");
            if (field == null || entries.Any(e => e.Field.Id == id)) return;
            entries.Add((i, field, owner));
        }
        if (owners.Count != 0) return;
        AppendLookupValues();
        if (!_wroteLookupTable) return;
        foreach (var entry in entries) {
            _lookupFields.Add(entry.Field.Id, (0x0f404064u + (uint)(entry.Field.Number - 1), entry.Owner));
            string path = "/Definition[" + entry.Index + "]";
            Handle(path + "/LookupTableGuid");
            if (Guid.TryParse(_document.CustomFields[entry.Index].Guid, out var guid) &&
                guid == ProjectCustomFieldIdentity.BuiltInGuid(entry.Field.Id)) Handle(path + "/Guid");
        }
    }

    private byte[] CreateLookupProperties(ProjectNativePropertySet properties) {
        var tables = new byte[24 + 38 * _lookupFields.Count];
        Put(tables, 0, _lookupFields.Count + 1);
        DefaultLookupOwner.ToByteArray().CopyTo(tables, 4);
        var links = new byte[8 + 8 * _lookupFields.Count];
        Put(links, 4, _lookupFields.Count);
        int index = 0;
        foreach (var entry in _lookupFields) {
            int offset = 24 + index * 38;
            entry.Value.Owner.ToByteArray().CopyTo(tables, offset);
            Put(tables, offset + 16, 1);
            Put(tables, offset + 20, 3);
            Put(tables, offset + 24, '.');
            Put(tables, offset + 32, 261);
            Put(links, 8 + index * 8, (int)entry.Key);
            Put(links, 12 + index * 8, (int)entry.Value.Assignment);
            index++;
        }
        properties.Set(0x0240138c, 0, tables);
        properties.Set(0x024013c5, 0, links);
        var assignment = new ProjectNativePropertySet();
        var trailer = LookupTrailer(true);
        var aliases = new byte[12 + trailer.Length];
        Put(aliases, 0, 8);
        Put(aliases, 4, 8);
        trailer.CopyTo(aliases, 12);
        assignment.Set(0x04400001, 0, aliases);
        _replacements[_profile.DataRoot + "/TBkndAssn/Props"] = assignment.Serialize(_options.MaxOutputBytes, _token);
        var row = new byte[36];
        Put(row, 0, 0x1002d);
        Put(row, 4, -1);
        for (int offset = 8; offset < row.Length; offset += 4) Put(row, offset, row.Length);
        return row;
    }

    private byte[] LookupTrailer(bool assignment) {
        var trailer = new byte[32 + 88 * _lookupFields.Count];
        Put(trailer, 0, 8);
        Put(trailer, 4, 8);
        Put(trailer, 12, 8);
        Put(trailer, 16, 8);
        Put(trailer, 24, _lookupFields.Count);
        Put(trailer, 28, 88 * _lookupFields.Count);
        int offset = 32;
        foreach (var entry in _lookupFields) {
            uint field = assignment ? entry.Value.Assignment : entry.Key;
            uint related = assignment ? entry.Key : entry.Value.Assignment;
            Put(trailer, offset, (int)field);
            Put(trailer, offset + 4, 8);
            Put(trailer, offset + 8, (int)related);
            Put(trailer, offset + 12, 7);
            Put(trailer, offset + 16, 1);
            ProjectCustomFieldIdentity.BuiltInGuid(field).ToByteArray().CopyTo(trailer, offset + 20);
            entry.Value.Owner.ToByteArray().CopyTo(trailer, offset + 36);
            if (!assignment) Put(trailer, offset + 84, 8);
            offset += 88;
        }
        return trailer;
    }
}
