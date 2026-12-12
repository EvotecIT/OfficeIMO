namespace OfficeIMO.Project;

internal sealed partial class ProjectNativeWriter {
    private static readonly Guid DefaultLookupOwner = new Guid("a0cb8b7e-2a8c-436d-0000-0000000000ff");
    private uint _lookupFieldId, _lookupAssignmentId;
    private Guid _lookupTableGuid;

    private void CreateLookupTable() {
        if (_document.OutlineCodes.Count != 1) return;
        var table = _document.OutlineCodes[0];
        if (!Guid.TryParse(table.Guid, out var guid) || guid == Guid.Empty || guid == DefaultLookupOwner ||
            table.LeafOnly != false || table.AllLevelsRequired != false || table.OnlyTableValuesAllowed != true ||
            table.Masks.Count != 1 || table.Masks[0] is not { Type: 3, Level: 1, Length: 0, Separator: "." }) return;
        int index = -1;
        for (int i = 0; i < _document.CustomFields.Count; i++) {
            _token.ThrowIfCancellationRequested();
            var candidate = _document.CustomFields[i];
            if (candidate.LookupTableGuid == null) continue;
            if (index >= 0 || candidate.LookupTableGuid != table.Guid || candidate.Formula != null) return;
            index = i;
        }
        if (index < 0) return;
        var field = _document.CustomFields[index];
        if (field.FieldId is not ("188743731" or "188743734")) return;
        AppendLookupValues(table);
        if (!_wroteLookupTable) return;
        _lookupFieldId = field.FieldId == "188743731" ? 0x0b400033u : 0x0b400036u;
        _lookupAssignmentId = field.FieldId == "188743731" ? 0x0f404064u : 0x0f404065u;
        _lookupTableGuid = guid;
        Handle("/Definition[" + index + "]/LookupTableGuid");
    }

    private byte[] CreateLookupProperties(ProjectNativePropertySet properties) {
        var tables = new byte[62];
        Put(tables, 0, 2);
        DefaultLookupOwner.ToByteArray().CopyTo(tables, 4);
        _lookupTableGuid.ToByteArray().CopyTo(tables, 24);
        Put(tables, 40, 1);
        Put(tables, 44, 3);
        Put(tables, 48, '.');
        Put(tables, 56, 261);
        properties.Set(0x0240138c, 0, tables);
        var links = new byte[16];
        Put(links, 4, 1);
        Put(links, 8, (int)_lookupFieldId);
        Put(links, 12, (int)_lookupAssignmentId);
        properties.Set(0x024013c5, 0, links);
        var assignment = new ProjectNativePropertySet();
        var aliases = new byte[132];
        Put(aliases, 0, 8);
        Put(aliases, 4, 8);
        LookupTrailer(_lookupAssignmentId, _lookupFieldId).CopyTo(aliases, 12);
        assignment.Set(0x04400001, 0, aliases);
        _replacements[_profile.DataRoot + "/TBkndAssn/Props"] = assignment.Serialize(_options.MaxOutputBytes, _token);
        var row = new byte[36];
        Put(row, 0, 0x1002d);
        Put(row, 4, -1);
        for (int offset = 8; offset < row.Length; offset += 4) Put(row, offset, row.Length);
        return row;
    }

    private byte[] LookupTrailer(uint field, uint related) {
        var trailer = new byte[120];
        Put(trailer, 0, 8);
        Put(trailer, 4, 8);
        Put(trailer, 12, 8);
        Put(trailer, 16, 8);
        Put(trailer, 24, 1);
        Put(trailer, 28, 88);
        Put(trailer, 32, (int)field);
        Put(trailer, 36, 8);
        Put(trailer, 40, (int)related);
        Put(trailer, 44, 7);
        Put(trailer, 48, 1);
        // Project's built-in field GUID ends with its big-endian field ID.
        new Guid("000039b7-8bbe-4ceb-82c4-fa8c00000000").ToByteArray().CopyTo(trailer, 52);
        for (int i = 0; i < 4; i++) trailer[67 - i] = (byte)(field >> (8 * i));
        _lookupTableGuid.ToByteArray().CopyTo(trailer, 68);
        if (field == _lookupFieldId) Put(trailer, 116, 8);
        return trailer;
    }
}
