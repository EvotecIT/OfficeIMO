using System.Globalization;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project;

internal static partial class ProjectNativeCodec {
    private static void ReadFieldMetadata(ProjectDocument document, OfficeCompoundFile file,
        Dictionary<uint, ProjectNativeValue> properties, Dictionary<uint, ProjectCustomFieldDefinition> definitions,
        ProjectLoadOptions options, ProjectNativeReadBudget budget, CancellationToken token) {
        if (!properties.TryGetValue(0x02401390, out var fields) || fields.Length < 8) return;
        int count = fields.Int32(4);
        if (fields.Int32() != fields.Length || count < 0 || count > (fields.Length - 8) / 8)
            throw new InvalidDataException("Invalid MPP14 custom field directory.");
        budget.TakeVariableValues(count);
        var known = new HashSet<uint>(ProjectCustomFieldIdentity.TaskFields.Concat(ProjectCustomFieldIdentity.ResourceFields).Select(f => f.Id));
        var seen = new HashSet<uint>();
        for (int i = 0; i < count; i++) {
            token.ThrowIfCancellationRequested();
            uint id = fields.UInt32(8 + i * 8);
            int start = fields.Int32(12 + i * 8);
            int end = i == count - 1 ? fields.Length : fields.Int32(20 + i * 8);
            if (!seen.Add(id) || start < 8 + count * 8 || end < start || end > fields.Length)
                throw new InvalidDataException("Invalid MPP14 custom field bounds.");
            var row = fields.Slice(start, end - start);
            if (row.Length < 36 || row.UInt32() is not (0x9du or 0x1002du)) continue;
            if (!known.Contains(id)) continue;
            if (!definitions.TryGetValue(id, out var definition)) {
                definition = document.CustomFields.Add();
                definition.FieldId = id.ToString(CultureInfo.InvariantCulture);
                definitions.Add(id, definition);
            }
            if (row.UInt32() == 0x1002d) {
                definition.FieldName = ProjectCustomFieldIdentity.TaskFields.Concat(ProjectCustomFieldIdentity.ResourceFields)
                    .Single(field => field.Id == id).Name;
                document.NativeSource!.LookupFields.Add(id);
                continue;
            }
            int limit = row.Int32(8);
            if (limit <= 36 || limit > row.Length) throw new InvalidDataException("Invalid MPP14 formula bounds.");
            int size = 0;
            while (size + 2 <= limit - 36 && row.UInt16(36 + size) != 0) size += 2;
            if (size + 2 > limit - 36) throw new InvalidDataException("Unterminated MPP14 formula.");
            definition.Formula = row.Slice(36, size).Unicode();
            definition.SummaryCalculation = 2;
        }
        var lookupIds = document.NativeSource!.LookupFields;
        if (lookupIds.Count == 0 || !properties.TryGetValue(0x0240138c, out var tables) ||
            tables.Length != 24 + 38 * lookupIds.Count || tables.Int32() != lookupIds.Count + 1) return;
        var owners = new Dictionary<Guid, ProjectCustomFieldDefinition>();
        if (!TryReadLookupOwners(file, lookupIds, definitions, owners, budget, token)) return;
        // Earlier single-table files have no separate field-to-table directory.
        if (lookupIds.Count == 1 && owners.Count == 0)
            owners.Add(new Guid(tables.Slice(24, 16).Copy()), definitions[lookupIds.Single()]);
        if (owners.Count != lookupIds.Count || owners.Values.Distinct().Count() != owners.Count) return;
        var groups = new Dictionary<Guid, List<(int Id, string Guid, string Text, string? Description)>>();
        for (int offset = 24; offset < tables.Length; offset += 38) {
            var owner = new Guid(tables.Slice(offset, 16).Copy());
            if (!owners.ContainsKey(owner) || groups.ContainsKey(owner) ||
                tables.Int32(offset + 16) != 1 || tables.Int32(offset + 20) != 3 ||
                tables.UInt16(offset + 24) != '.' || tables.UInt16(offset + 32) != 261) return;
            groups.Add(owner, new List<(int, string, string, string?)>());
        }
        var lookup = Table(file, ProjectNativeProfile.Mpp14, properties, "OutlCode", 0x19, options, budget, token);
        foreach (var record in lookup.Records) {
            token.ThrowIfCancellationRequested();
            record.Uid = record.Integer(0x16400000) ?? -1;
            if (record.Uid <= 0) continue;
            if (record.Value(0x16400019) is not ProjectNativeValue owner || owner.Length != 16 ||
                !groups.TryGetValue(new Guid(owner.Copy()), out var entries) ||
                record.Value(0x16400013) is not ProjectNativeValue reference || reference.Length != 16 ||
                record.Integer(0x16400015) != 21 || record.Integer(0x1640000d) != 0 ||
                record.Text(0x16400016) is not string text) return;
            entries.Add((record.Uid, new Guid(reference.Copy()).ToString("D").ToUpperInvariant(), text, record.Text(0x16400008)));
        }
        foreach (var group in groups)
            if (group.Value.Count != 0) ReadFlatLookup(document, owners[group.Key], group.Key, group.Value, token);
    }

    private static bool TryReadLookupOwners(OfficeCompoundFile file, HashSet<uint> lookupIds,
        Dictionary<uint, ProjectCustomFieldDefinition> definitions, Dictionary<Guid, ProjectCustomFieldDefinition> owners,
        ProjectNativeReadBudget budget, CancellationToken token) {
        // Table order is independent of field order. The task property
        // stream links each local field to a table by its owner GUID.
        if (!file.Streams.TryGetValue(ProjectNativeProfile.Mpp14.DataRoot + "/TBkndTask/Props", out var bytes) ||
            !ProjectNativeProperties.Read(bytes, token).TryGetValue(0x04400001, out var directory)) return true;
        int offset = 0;
        for (int i = 0; i < 3; i++) {
            if (directory.Length - offset < 12) return false;
            int length = directory.Int32(offset);
            if (length < 8 || length > directory.Length - offset - 4 || directory.Int32(offset + 4) != length) return false;
            offset += length + 4;
        }
        if (directory.Length == offset) return true;
        if (directory.Length - offset < 8) return false;
        int entries = directory.Int32(offset);
        if (entries < 0 || entries > (directory.Length - offset - 8) / 88 || directory.Int32(offset + 4) != entries * 88) return false;
        if (entries == 0) return true;
        var fieldGuids = new Dictionary<uint, Guid>();
        budget.TakeVariableValues(entries);
        offset += 8;
        for (int i = 0; i < entries; i++, offset += 88) {
            token.ThrowIfCancellationRequested();
            uint field = directory.UInt32(offset);
            if (!lookupIds.Contains(field)) continue;
            if (!ProjectCustomFieldIdentity.TaskFields.Any(f => f.Id == field && f.Kind == "Text") ||
                directory.Int32(offset + 4) != 8 || directory.Int32(offset + 16) != 1) return false;
            var guid = new Guid(directory.Slice(offset + 36, 16).Copy());
            if (owners.ContainsKey(guid) || fieldGuids.ContainsKey(field)) return false;
            fieldGuids.Add(field, new Guid(directory.Slice(offset + 20, 16).Copy()));
            owners.Add(guid, definitions[field]);
        }
        if (owners.Count != lookupIds.Count) return false;
        foreach (var item in fieldGuids) definitions[item.Key].Guid = item.Value.ToString("D").ToUpperInvariant();
        return true;
    }

    private static void ReadFlatLookup(ProjectDocument document, ProjectCustomFieldDefinition definition, Guid identity,
        List<(int Id, string Guid, string Text, string? Description)> entries, CancellationToken token) {
        var code = document.OutlineCodes.Add();
        code.Guid = definition.LookupTableGuid = identity.ToString("D").ToUpperInvariant();
        code.LeafOnly = code.AllLevelsRequired = false;
        code.OnlyTableValuesAllowed = true;
        var mask = code.Masks.Add();
        mask.Type = 3; mask.Level = 1; mask.Length = 0; mask.Separator = ".";
        foreach (var entry in entries) {
            token.ThrowIfCancellationRequested();
            var value = code.Values.Add();
            value.ValueId = entry.Id;
            value.Guid = entry.Guid;
            value.Value = entry.Text;
            value.Type = 21;
            value.ParentValueId = 0;
            value.Description = entry.Description;
        }
    }

    private static void ReadLookupSelection(ProjectDocument document, ProjectCustomFieldDefinition definition,
        ProjectNativeValue reference, ProjectCollection<ProjectCustomFieldValue> values) {
        if (reference.Length == 26 && reference.UInt16() == 0x701 && definition.LookupTableGuid != null) {
            string key = new Guid(reference.Slice(6, 16).Copy()).ToString("D").ToUpperInvariant();
            var row = document.OutlineCodes.Single(c => c.Guid == definition.LookupTableGuid).Values
                .SingleOrDefault(v => v.ValueId == reference.Int32(2) && v.Guid == key);
            if (row != null) {
                var value = values.Add();
                value.FieldId = definition.FieldId;
                value.Value = row.Value;
                value.ValueGuid = key;
                value.ValueId = row.ValueId!.Value.ToString(CultureInfo.InvariantCulture);
                return;
            }
        }
        Warn(document, "PROJECT_NATIVE_LOOKUP_OPAQUE", "The selected value cannot be resolved from the native lookup table.", "/CustomField[" + definition.FieldId + "]");
    }
}
