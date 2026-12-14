namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private readonly Dictionary<AccessTable, Dictionary<int, AccessRowEdit>> _pendingRows = new();

        private bool _readingEdits;

        private void EnsureNotReadingEdits() {
            if (_readingEdits) throw new InvalidOperationException("Finish supplying Access edits before changing the document or closing the update.");
        }

        internal void EditRows(AccessTable table, IEnumerable<AccessRowEdit> edits, CancellationToken cancellationToken) {
            EnsureMutationAllowed();
            ArgumentNullException.ThrowIfNull(edits);
            cancellationToken.ThrowIfCancellationRequested();
            AccessNativeDatabase? source = _mutation?.ReadProjection ?? NativeDatabase;
            if (source == null || CatalogStatus != AccessCatalogStatus.Decoded || source.SelectedTables != null ||
                table.IsSystem || table.IsLinked || table.NativeDefinitionPage == null)
                throw new NotSupportedException("Row edits require a fully loaded local Access table.");
            if (Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12) &&
                !AccessNativeWriter.SupportsUserScalarUpdateProfile(NativeHeader))
                throw new NotSupportedException("Offline row edits are not qualified for this Access profile.");

            using AccessUpdateScope? scope = HasActiveUpdate ? null : BeginUpdate();
            Dictionary<int, AccessRowEdit> batch;
            _readingEdits = true;
            try {
                batch = ReadRowEdits(edits, source.MaxRows, cancellationToken);
            } finally {
                _readingEdits = false;
            }
            if (_pendingRows.TryGetValue(table, out var existing)) {
                if (batch.Count + (long)existing.Count > source.MaxRows) throw RowEditLimit(source.MaxRows);
                if (batch.Keys.Any(existing.ContainsKey)) throw new ArgumentException("Specify at most one Access row edit per primary key.", nameof(edits));
                foreach (var pair in batch) existing.Add(pair.Key, pair.Value);
            } else _pendingRows.Add(table, batch);
            scope?.Commit(cancellationToken);
        }

        private void ApplyTableChanges(CancellationToken cancellationToken) {
            AccessNativeDatabase source = _mutation?.ReadProjection ?? NativeDatabase!;
            long maximumBytes = new AccessSaveOptions().MaxOutputBytes;
            using var allowance = source.PreserveMutationMetadataAllowance();
            AccessNativeWriter writer = AccessNativeWriter.StartTableEdit(source, maximumBytes, cancellationToken);
            if (_newTables.Count != 0) {
                AccessNativeWriter.RequireTableCatalog(this, source, cancellationToken);
                writer.AddTables(source, _newTables);
            }
            var edits = PlanCascades(source, cancellationToken);
            foreach (var batch in edits) {
                cancellationToken.ThrowIfCancellationRequested();
                AccessTable table = batch.Key;
                AccessNativeTable native = ResolveNativeReadTable(table, cancellationToken)!;
                var pending = batch.Value;
                bool updateOnly = pending.Values.All(edit => edit.Kind == AccessRowEdit.Operation.Update);
                bool scalarUpdate = AccessNativeWriter.SupportsUserScalarUpdateProfile(NativeHeader) && updateOnly &&
                    (Profile != AccessFormatProfile.Ace12 ||
                        native.Indexes.Any(index => index.Descending.Any(descending => descending) ||
                            index.Columns.Any(c => c.Type == 10 && (c.SortOrder != 1033 || c.SortVersion != 0))) ||
                        table.Columns.Any(column => column.DataType is not (AccessDataType.Int32 or AccessDataType.AutoNumber or AccessDataType.ShortText))) &&
                    !pending.Values.Any(edit => edit.Values!.Keys.Any(name => {
                        AccessColumn field = table.Columns[name];
                        return field.DataType is AccessDataType.LongText or AccessDataType.Binary or AccessDataType.Decimal ||
                            table.Indexes.Any(index => index.Columns.Contains(field));
                    }));
                ValidateEditableTable(table, updateOnly);
                if (scalarUpdate) {
                    writer.UpdateScalarFields(source, native, PlanScalarUpdates(table, native, pending, cancellationToken));
                } else {
                    int keyOrdinal = AccessNativeWriter.ValidateUserTable(source, native);
                    var additions = new List<object?[]>();
                    var updates = new Dictionary<uint, object?[]>();
                    var removals = new HashSet<uint>();
                    // Planning consumes matched keys. Keep the pending set intact if commit fails.
                    PlanTableRowChanges(table, native, keyOrdinal, new Dictionary<int, AccessRowEdit>(pending),
                        additions, updates, removals, cancellationToken);
                    writer.EditUserRows(source, native, additions, removals, updates);
                }
            }

            using var candidate = OpenCandidate(writer, maximumBytes, cancellationToken);
            ValidateRelationships(candidate, edits.Keys, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            NativeMutation? previous = _mutation;
            if (_newTables.Count != 0) AccessNativeWriter.RequireTableCatalog(candidate, candidate.NativeDatabase!, cancellationToken);
            BindNewTables(candidate);
            _mutation = BindCandidate(candidate, writer, previous?.ProjectBytes);
            foreach (AccessTable table in edits.Keys) Changed(() => { }, table.Id, "rows.edit");
        }

        private void ValidateEditableTable(AccessTable table, bool updateOnly) {
            if (Catalog.Any(entry => entry.NativeType == 1 && StringComparer.OrdinalIgnoreCase.Equals(entry.Name, table.Name) &&
                    entry.NativePayloads.ContainsKey("LvExtra")))
                throw new NotSupportedException("Row edits do not invoke or bypass table data macros.");

            if (table.Diagnostics.Count != 0 || table.Columns.Any(column => column.Diagnostics.Count != 0) ||
                HasUnqualifiedRowProperties(table.Properties, updateOnly) ||
                table.Columns.Any(column => HasUnqualifiedRowProperties(column.Properties, updateOnly)))
                throw new NotSupportedException("The selected table has unqualified row properties, defaults, or validation rules.");

        }

        private static bool HasUnqualifiedRowProperties(IReadOnlyDictionary<string, object?> properties, bool scalarUpdate) {
            foreach (var property in properties) {
                if (property.Value is AccessOpaqueValue) return true;
                switch (property.Key.ToUpperInvariant()) {
                    // An update neither inserts a row nor evaluates its defaults.
                    case "DEFAULTVALUE" when scalarUpdate:
                        break;
                    case "DEFAULTVALUE":
                    case "VALIDATIONRULE":
                    case "INPUTMASK":
                    case "ROWSOURCE":
                        if (property.Value != null && !(property.Value is string text && string.IsNullOrEmpty(text))) return true;
                        break;
                    case "ALLOWZEROLENGTH":
                    case "REQUIRED":
                        if (!(property.Value is bool)) return true;
                        break;
                    case "DESCRIPTION":
                    case "CAPTION":
                    case "FORMAT":
                    case "VALIDATIONTEXT":
                    case "UNICODECOMPRESSION":
                    case "DECIMALPLACES":
                    case "DISPLAYCONTROL":
                    case "IMEMODE":
                    case "IMESENTENCEMODE":
                    case "COLUMNWIDTH":
                    case "COLUMNORDER":
                    case "COLUMNHIDDEN":
                    case "ORDINALPOSITION":
                        break;
                    case "NEWVALUES":
                        if (property.Value is not (0 or (byte)0 or (short)0)) return true;
                        break;
                    default:
                        return true;
                }
            }
            return false;
        }

        private static OfficeLimitExceededException RowEditLimit(long maximumRows) =>
            new(OfficeLimitOwners.Access, nameof(AccessLoadOptions.MaxRows), maximumRows, message: "The Access row edit batch exceeds MaxRows.");

        private static Dictionary<int, AccessRowEdit> ReadRowEdits(IEnumerable<AccessRowEdit> edits, long maximumRows,
            CancellationToken cancellationToken) {
            var pending = new Dictionary<int, AccessRowEdit>();
            foreach (AccessRowEdit edit in edits) {
                cancellationToken.ThrowIfCancellationRequested();
                if (edit == null) throw new ArgumentException("An Access row edit cannot be null.", nameof(edits));
                if (pending.Count >= maximumRows) throw RowEditLimit(maximumRows);
                if (pending.ContainsKey(edit.Key)) throw new ArgumentException("Specify at most one Access row edit per primary key.", nameof(edits));
                pending.Add(edit.Key, edit);
            }
            if (pending.Count == 0) throw new ArgumentException("Specify at least one Access row edit.", nameof(edits));
            return pending;
        }

        private static Dictionary<int, Dictionary<AccessNativeColumn, object?>> PlanScalarUpdates(AccessTable table,
            AccessNativeTable native, IReadOnlyDictionary<int, AccessRowEdit> pending, CancellationToken cancellationToken) {
            var indexed = new HashSet<AccessNativeColumn>(native.Indexes.SelectMany(index => index.Columns));
            var changes = new Dictionary<int, Dictionary<AccessNativeColumn, object?>>();
            foreach (var edit in pending) {
                cancellationToken.ThrowIfCancellationRequested();
                if (edit.Value.Values!.Count == 0) throw new ArgumentException("An Access row update requires at least one field value.");
                var fields = new Dictionary<AccessNativeColumn, object?>();
                foreach (var field in edit.Value.Values) {
                    AccessColumn column = table.Columns[field.Key];
                    AccessNativeColumn physical = native.Columns[table.Columns.Items.IndexOf(column)];
                    if (indexed.Contains(physical)) throw new ArgumentException($"Access field '{column.Name}' belongs to a native index.");
                    ValidateEditedValue(column, field.Value);
                    fields.Add(physical, field.Value);
                }
                changes.Add(edit.Key, fields);
            }
            return changes;
        }

        private static void PlanTableRowChanges(AccessTable table, AccessNativeTable native, int keyOrdinal,
            Dictionary<int, AccessRowEdit> pending, List<object?[]> additions, Dictionary<uint, object?[]> updates, HashSet<uint> removals,
            CancellationToken cancellationToken) {
            var keys = new HashSet<int>();
            var targets = new HashSet<int>();
            foreach (var edit in pending.Values) {
                if (edit.NewKey is not int newKey) continue;
                if (table.Columns[keyOrdinal].IsAutoNumber)
                    throw new NotSupportedException("An AutoNumber primary key cannot be reassigned.");
                if (!targets.Add(newKey) || pending.ContainsKey(newKey))
                    throw new ArgumentException("Choose a distinct unused primary key for each change.");
            }
            using var reader = new AccessNativeRowCursor(native, cancellationToken);
            while (reader.Read(cancellationToken)) {
                if (!(reader.GetValue(keyOrdinal, cancellationToken) is int key) || !keys.Add(key))
                    throw new InvalidDataException("The native Access primary key is null, repeated, or invalid.");
                if (targets.Contains(key)) throw new InvalidDataException("A requested replacement key already exists.");
                if (!pending.TryGetValue(key, out AccessRowEdit? edit)) continue;

                if (edit.Kind == AccessRowEdit.Operation.Insert)
                    throw new ArgumentException($"Cannot insert a row with an existing primary key {key}.");
                pending.Remove(key);
                if (edit.Kind == AccessRowEdit.Operation.Delete) {
                    removals.Add(reader.CurrentPointer);
                    continue;
                }

                var values = new object?[native.Columns.Count];
                for (int ordinal = 0; ordinal < values.Length; ordinal++)
                    if (!edit.Values!.ContainsKey(native.Columns[ordinal].Name))
                        values[ordinal] = reader.Current.ValueForUpdate(ordinal, cancellationToken);
                if (edit.NewKey is int replacement) values[keyOrdinal] = replacement;
                ApplyRowEditValues(table, keyOrdinal, edit, values);
                updates.Add(reader.CurrentPointer, values);
            }

            foreach (AccessRowEdit edit in pending.Values) {
                cancellationToken.ThrowIfCancellationRequested();
                if (edit.Kind != AccessRowEdit.Operation.Insert)
                    throw new ArgumentException($"No native Access row has primary key {edit.Key}.");
                if (table.Columns.Items[keyOrdinal].IsAutoNumber && (edit.Key < 1 || edit.Key == int.MaxValue))
                    throw new ArgumentException("An inserted sequential AutoNumber key must be positive and leave space for the next key.");
                var values = new object?[native.Columns.Count];
                values[keyOrdinal] = edit.Key;
                ApplyRowEditValues(table, keyOrdinal, edit, values);
                additions.Add(values);
            }
        }

        private static void ApplyRowEditValues(AccessTable table, int keyOrdinal, AccessRowEdit edit, object?[] values) {
            IReadOnlyDictionary<string, object?> changes = edit.Values!;
            if (edit.Kind == AccessRowEdit.Operation.Update && changes.Count == 0)
                throw new ArgumentException("An Access row update requires at least one field value.");
            foreach (var change in changes) {
                AccessColumn column = table.Columns[change.Key];
                int ordinal = table.Columns.Items.IndexOf(column);
                if (ordinal == keyOrdinal) throw new ArgumentException("Supply the primary key as the edit key, outside the field values.");
                values[ordinal] = change.Value;
            }

            for (int ordinal = 0; ordinal < values.Length; ordinal++) {
                AccessColumn column = table.Columns.Items[ordinal];
                if (edit.Kind == AccessRowEdit.Operation.Insert && column.DataType == AccessDataType.Boolean && !changes.ContainsKey(column.Name))
                    values[ordinal] = false;
                if (edit.Kind != AccessRowEdit.Operation.Insert && !changes.ContainsKey(column.Name) && values[ordinal] is ("" or AccessNativeRow.StoredLongValue))
                    continue; // An unchanged stored empty string can predate the current rule.
                ValidateEditedValue(column, values[ordinal]);
            }
        }

        private static void ValidateEditedValue(AccessColumn column, object? value) {
            column.ValidateValue(value);
            if (value == null && (column.DataType == AccessDataType.Boolean ||
                column.IsRequired))
                throw new ArgumentException($"Access field '{column.Name}' requires a value.");
            if (value is string text && (text.IndexOf('\0') >= 0 || text.StartsWith("\uFEFF", StringComparison.Ordinal) ||
                (text.Length == 0 && !column.AllowZeroLength)))
                throw new ArgumentException($"Access field '{column.Name}' does not accept that text value.");
        }

        // A scope can replace a parent and redirect children in either order. Check the final
        // native rows, including unchanged tables, before making the candidate visible.
        private static void ValidateRelationships(AccessDocument candidate, IEnumerable<AccessTable> edited, CancellationToken cancellationToken) {
            var affected = new HashSet<string>(edited.Select(table => table.Name), StringComparer.OrdinalIgnoreCase);
            foreach (var relation in candidate.Relationships) {
                if (!relation.IsEnforced || (!affected.Contains(relation.Parent.Table.Name) && !affected.Contains(relation.Child.Table.Name))) continue;
                ValidateRelationship(relation, cancellationToken);
            }
        }

        private static void ValidateRelationship(AccessRelationship relation, CancellationToken cancellationToken) {
            if (relation.Fields.Count != 1 || relation.Parent.DataType is not (AccessDataType.Int32 or AccessDataType.AutoNumber) ||
                relation.Child.DataType is not (AccessDataType.Int32 or AccessDataType.AutoNumber))
                throw new NotSupportedException($"Relationship '{relation.Name}' requires an unsupported key comparison.");
            var parents = new HashSet<int>();
            using (var rows = relation.Parent.Table.OpenDataReader(cancellationToken)) {
                int ordinal = rows.GetOrdinal(relation.Parent.Name);
                while (rows.Read()) {
                    if (!rows.IsDBNull(ordinal) && !parents.Add(rows.GetInt32(ordinal)))
                        throw new InvalidDataException($"Relationship '{relation.Name}' has duplicate parent keys.");
                }
            }
            using (var rows = relation.Child.Table.OpenDataReader(cancellationToken)) {
                int ordinal = rows.GetOrdinal(relation.Child.Name);
                while (rows.Read()) {
                    if (!rows.IsDBNull(ordinal) && !parents.Contains(rows.GetInt32(ordinal)))
                        throw new InvalidDataException($"The edit leaves an unmatched child key in relationship '{relation.Name}'.");
                }
            }
        }
    }
}
