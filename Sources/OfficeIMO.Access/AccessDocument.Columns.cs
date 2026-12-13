namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        internal void ChangeColumn(AccessColumn field, string? name, AccessColumn? type) {
            EnsureMutationAllowed();
            field.EnsureAttached();
            var table = field.Table;
            table.EnsureAttached();
            if (table.IsSystem || table.IsLinked || _pendingRows.ContainsKey(table))
                throw new NotSupportedException("The selected table is not local or has pending row changes.");
            if (type == null && name == field.Name) return;
            if (name == null && table.Columns.Count == 1) throw new InvalidOperationException("The table needs at least one field.");
            if (name != null && table.Columns.Any(c => c != field && StringComparer.OrdinalIgnoreCase.Equals(c.Name, name)))
                throw new ArgumentException("A field with this name already exists.", nameof(name));
            if (table.Indexes.Any(i => i.Columns.Contains(field)) ||
                Queries.Any(q => q.Model == null || (name != null && q.Model.Shadows(table, name)) ||
                    ((name == null || type != null) && q.Model.References(field))) ||
                Relationships.Any(r => r.Fields.Any(f => f.Parent == field || f.Child == field)))
                throw new NotSupportedException("Remove the dependent index, relationship or query before changing this field.");
            if (type != null && !CanChangeType(field.DataType, type.DataType))
                throw new NotSupportedException("This field conversion does not have a qualified lossless mapping.");

            string operation = name == null ? "column.remove" : type == null ? "column.rename" : "column.type";
            if (table.NativeDefinitionPage == null) {
                EnsureMutable(table);
                ChangeModeledColumn(field, name, type, operation);
                return;
            }

            RequireKnownReferences();
            if (table.Indexes.Any(i => i.IsForeignKey) || Relationships.Any(r => r.Parent.Table == table || r.Child.Table == table))
                throw new NotSupportedException("A table rebuild cannot move a relationship index.");
            var metadata = table.NativeProperties;
            var record = Catalog.Single(e => e.NativeType == 1 && e.NativeId == table.NativeDefinitionPage.Value);
            var prior = record.NativeRecord;
            int position = table.Columns.Items.IndexOf(field);
            var old = (field.Name, field.DataType, field.MaxLength);
            EditCatalog(field.Id, operation,
                (writer, source) => {
                    using var model = Create(new AccessCreateOptions { Format = Format });
                    var diagnostics = new List<AccessDiagnostic>();
                    long bytes = new AccessSaveOptions().MaxOutputBytes;
                    CopyConversionTable(model, table, diagnostics, ref bytes, default);
                    if (diagnostics.Count != 0) throw new NotSupportedException("The table rebuild would omit field properties.");
                    var copy = model.Tables[table.Name];
                    model.ChangeColumn(copy.Columns[field.Name], name, type);
                    writer.ReplaceTable(ResolveNativeReadTable(table)!, copy, field, name);
                },
                candidate => {
                    var stored = candidate.Tables[table.Name];
                    if (stored.RowCount != table.RowCount || stored.Columns.Count != table.Columns.Count - (name == null ? 1 : 0) ||
                        (name != null && (stored.Columns[name].DataType != (type?.DataType ?? field.DataType) ||
                         stored.Columns[name].MaxLength != (type == null ? field.MaxLength : type.MaxLength))))
                        throw new InvalidDataException("A field edit changed the requested schema or row count.");
                    if (stored.Diagnostics.Count != 0) throw new InvalidDataException("A field property map became unbound.");
                    foreach (var column in table.Columns) {
                        if (column == field && name == null) continue;
                        var properties = stored.Columns[column == field ? name! : column.Name].Properties;
                        if (properties.Count != column.Properties.Count || column.Properties.Any(p =>
                            !properties.TryGetValue(p.Key, out object? actual) || !Equals(actual, p.Value)))
                            throw new InvalidDataException("A field change altered the stored properties of a retained column.");
                    }
                    record.NativeRecord = candidate.Catalog.Single(e => e.NativeId == record.NativeId).NativeRecord;
                    table.NativeProperties = stored.NativeProperties;
                    ApplyColumn(field, name, type);
                },
                () => {
                    table.NativeProperties = metadata;
                    record.NativeRecord = prior;
                    if (name == null) { table.Columns.Items.Insert(position, field); field.Attached = true; }
                    (field.Name, field.DataType, field.MaxLength) = old;
                });
        }

        private static bool CanChangeType(AccessDataType from, AccessDataType to) => from switch {
            AccessDataType.Byte => to is AccessDataType.Int16 or AccessDataType.Int32,
            AccessDataType.Int16 => to == AccessDataType.Int32,
            AccessDataType.Single => to == AccessDataType.Double,
            AccessDataType.ShortText => to == AccessDataType.ShortText,
            _ => false
        };

        private static void ApplyColumn(AccessColumn field, string? name, AccessColumn? type) {
            if (name == null) {
                field.Table.Columns.Items.Remove(field);
                field.Attached = false;
            } else {
                field.Name = name;
                if (type != null) { field.DataType = type.DataType; field.MaxLength = type.MaxLength; }
            }
        }

        private void ChangeModeledColumn(AccessColumn field, string? name, AccessColumn? type, string operation) {
            int position = field.Table.Columns.Items.IndexOf(field);
            var old = (field.Name, field.DataType, field.MaxLength);
            var changes = new List<(Dictionary<string, object?> Row, object? Before, object? After)>();
            foreach (var row in field.Table.Rows) {
                if (!row.TryGetValue(field.Name, out var value)) continue;
                object? next = value == null ? null : type?.DataType switch {
                    AccessDataType.Int16 => Convert.ToInt16(value),
                    AccessDataType.Int32 => Convert.ToInt32(value),
                    AccessDataType.Double => Convert.ToDouble(value),
                    _ => value
                };
                type?.ValidateValue(next);
                changes.Add((row, value, next));
            }
            foreach (var change in changes) {
                change.Row.Remove(old.Name);
                if (name != null) change.Row[name] = change.After;
            }
            ApplyColumn(field, name, type);
            void Undo() {
                if (name == null) { field.Table.Columns.Items.Insert(position, field); field.Attached = true; }
                (field.Name, field.DataType, field.MaxLength) = old;
                foreach (var change in changes) {
                    if (name != null) change.Row.Remove(name);
                    change.Row[old.Name] = change.Before;
                }
            }
            try {
                foreach (var query in Queries)
                    if (query.Model!.References(field.Table)) query.Model.Validate(this);
            } catch {
                Undo();
                throw;
            }
            Changed(Undo, field.Id, operation);
        }
    }
}
