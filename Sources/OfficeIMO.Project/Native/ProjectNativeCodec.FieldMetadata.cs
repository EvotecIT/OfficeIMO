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
        if (document.NativeSource!.LookupFields.Count == 1 && properties.TryGetValue(0x0240138c, out var tables) &&
            tables.Length == 62 && tables.Int32() == 2 && tables.Int32(40) == 1 && tables.Int32(44) == 3 &&
            tables.UInt16(48) == '.' && tables.UInt16(56) == 261) {
            var id = document.NativeSource.LookupFields.Single();
            var lookup = Table(file, ProjectNativeProfile.Mpp14, properties, "OutlCode", 0x19, options, budget, token);
            ReadFlatLookup(document, definitions[id], lookup, new Guid(tables.Slice(24, 16).Copy()), token);
        }
    }

    private static void ReadFlatLookup(ProjectDocument document, ProjectCustomFieldDefinition definition,
        ProjectNativeTable table, Guid identity, CancellationToken token) {
        var entries = new List<(int Id, string Guid, string Text, string? Description)>();
        foreach (var record in table.Records) {
            token.ThrowIfCancellationRequested();
            record.Uid = record.Integer(0x16400000) ?? -1;
            if (record.Uid <= 0) continue;
            if (record.Value(0x16400019) is not ProjectNativeValue owner || new Guid(owner.Copy()) != identity ||
                record.Value(0x16400013) is not ProjectNativeValue reference || record.Integer(0x16400015) != 21 ||
                record.Text(0x16400016) is not string text) return;
            entries.Add((record.Uid, new Guid(reference.Copy()).ToString("D").ToUpperInvariant(), text, record.Text(0x16400008)));
        }
        if (entries.Count == 0) return;
        var code = document.OutlineCodes.Add();
        code.Guid = definition.LookupTableGuid = identity.ToString("D").ToUpperInvariant();
        code.LeafOnly = code.AllLevelsRequired = false;
        code.OnlyTableValuesAllowed = true;
        var mask = code.Masks.Add();
        mask.Type = 3; mask.Level = 1; mask.Length = 0; mask.Separator = ".";
        foreach (var entry in entries) {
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
