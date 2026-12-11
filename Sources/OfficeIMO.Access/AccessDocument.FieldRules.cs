using System.Collections.ObjectModel;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        internal void SetFieldRule(AccessColumn field, string rule, bool value) {
            EnsureMutationAllowed();
            field.EnsureAttached();
            var table = field.Table;
            table.EnsureAttached();
            if (field.IsCalculated || field.IsAutoNumber || field.DataType is AccessDataType.Complex or AccessDataType.Unknown)
                throw new NotSupportedException("This field has engine-managed semantics.");
            if (value == (rule == "Required" ? field.IsRequired : field.AllowZeroLength)) return;
            var properties = field.Properties;
            if (table.NativeDefinitionPage == null) {
                EnsureMutable(table);
                var updated = properties.ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.OrdinalIgnoreCase);
                updated[rule] = value;
                field.Properties = new ReadOnlyDictionary<string, object?>(updated);
                Changed(() => field.Properties = properties, field.Id, "column." + rule);
                return;
            }

            ValidateEditableTable(table, updateOnly: true);
            var entry = Catalog.Single(e => e.NativeId == table.NativeDefinitionPage.Value && e.NativeType == 1);
            var original = entry.NativeRecord;
            var map = table.NativeProperties;
            EditTableDefinition(table, field.Id, "column." + rule,
                (writer, native) => writer.SetFieldRule(native, field, rule, value),
                result => result.Columns[field.Name].Properties.TryGetValue(rule, out var actual) && Equals(actual, value),
                result => {
                    entry.NativeRecord = result.Document.Catalog.Single(e => e.NativeType == 1 && e.NativeId == entry.NativeId).NativeRecord;
                    field.Properties = result.Columns[field.Name].Properties;
                    table.NativeProperties = result.NativeProperties;
                },
                () => {
                    entry.NativeRecord = original;
                    table.NativeProperties = map;
                    field.Properties = properties;
                });
        }
    }
}
