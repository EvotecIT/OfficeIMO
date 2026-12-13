namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private readonly List<AccessTable> _newTables = new List<AccessTable>();

        internal void AddNativeTable(AccessTable table) {
            EnsureMutationAllowed();
            RequireCatalogEdit();
            if (!HasActiveUpdate)
                throw new InvalidOperationException("Use BeginUpdate to define the new table and its columns together.");
            if (Tables.Any(t => StringComparer.OrdinalIgnoreCase.Equals(t.Name, table.Name)) ||
                SystemTables.Any(t => StringComparer.OrdinalIgnoreCase.Equals(t.Name, table.Name)))
                throw new ArgumentException("A table with this name already exists.", nameof(table));
            _newTables.Add(table);
            Tables.AddItem(table, table);
        }

        private bool SupportsCatalogEdit(bool allowSavedQueries) =>
            Profile is AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12 &&
            CatalogStatus == AccessCatalogStatus.Decoded &&
            (_mutation?.ReadProjection ?? NativeDatabase) is { SelectedTables: null, DecodeApplicationObjects: true } &&
            (allowSavedQueries || Queries.Count == 0) && Forms.Count == 0 && Reports.Count == 0 && Macros.Count == 0 &&
            VbaProject.Modules.Count == 0 && DataMacros.Count == 0 &&
            (ApplicationStreams.Count == 0 || (allowSavedQueries && HasEmptyDesktopApplication())) &&
            CodePage == 1252 && SortOrder == 1033 && Tables.All(t => !t.IsLinked);

        private AccessNativeDatabase RequireCatalogEdit(bool allowSavedQueries = false) {
            if (!SupportsCatalogEdit(allowSavedQueries))
                throw new NotSupportedException("This operation requires a fully loaded local Jet 4 or ACE 12 table catalog.");
            return _mutation?.ReadProjection ?? NativeDatabase!;
        }

        internal void ChangeTable(AccessTable table, string? name) {
            EnsureMutationAllowed();
            table.EnsureAttached();
            if (table.IsSystem || table.IsLinked || _newTables.Contains(table) || _pendingRows.ContainsKey(table))
                throw new NotSupportedException("Rename or remove only a local table without pending row or creation changes.");
            if (name == table.Name) return;
            if (name != null && name.StartsWith("MSys", StringComparison.OrdinalIgnoreCase))
                throw new NotSupportedException("Names beginning with MSys are reserved for native system tables.");
            if (name != null && Tables.Concat(SystemTables).Any(t => t != table && StringComparer.OrdinalIgnoreCase.Equals(t.Name, name)))
                throw new ArgumentException("A table with this name already exists.", nameof(name));
            if (Queries.Any(q => q.Model == null || (name == null && q.Model.References(table)) ||
                    StringComparer.OrdinalIgnoreCase.Equals(q.Name, name)) || Relationships.Any(r => r.Parent.Table == table || r.Child.Table == table))
                throw new NotSupportedException("Saved queries or a relationship can depend on this table.");
            string oldName = table.Name;
            int position = Tables.Items.IndexOf(table);
            string operation = name == null ? "table.remove" : "table.rename";
            void SetPresent(bool present) {
                if (present) Tables.Items.Insert(position, table);
                else Tables.Items.RemoveAt(position);
                table.Attached = present;
                foreach (var column in table.Columns) column.Attached = present;
                foreach (var index in table.Indexes) index.Attached = present;
            }
            void Apply() {
                if (name == null) SetPresent(false);
                else table.Name = name;
            }
            void Undo() {
                if (name == null) SetPresent(true);
                else table.Name = oldName;
            }
            if (NativeDatabase == null) {
                Apply();
                try {
                    if (name != null)
                        foreach (var query in Queries)
                            if (query.Model!.References(table)) query.Model.Validate(this);
                } catch {
                    Undo();
                    throw;
                }
                Changed(Undo, table.Id, operation);
                return;
            }

            RequireKnownReferences();
            int id = table.NativeDefinitionPage!.Value;
            var entry = Catalog.Single(e => e.NativeType == 1 && e.NativeId == id);
            var record = entry.NativeRecord;
            int catalogPosition = Catalog.Items.IndexOf(entry);
            EditCatalog(table.Id, operation,
                (writer, database) => writer.ChangeCatalogEntry(database, id, name),
                candidate => {
                    if (name == null) {
                        if (candidate.Catalog.Any(e => e.NativeId == id)) throw new InvalidDataException("A removed table remains in the catalog.");
                        entry.Attached = false;
                        Catalog.Items.RemoveAt(catalogPosition);
                    } else {
                        if (candidate.Tables[name].NativeDefinitionPage != id)
                            throw new InvalidDataException("A renamed table lost its native identity.");
                        entry.NativeRecord = candidate.Catalog.Single(e => e.NativeId == id).NativeRecord;
                        entry.Name = name;
                    }
                    Apply();
                },
                () => {
                    Undo();
                    if (name == null) { entry.Attached = true; Catalog.Items.Insert(catalogPosition, entry); }
                    entry.Name = oldName;
                    entry.NativeRecord = record;
                });
        }

        private void RequireKnownReferences() {
            if (Diagnostics.Count != 0 || Tables.Any(t => t.Diagnostics.Count != 0 || t.Properties.Count != 0 ||
                t.Columns.Any(c => c.IsCalculated || c.Diagnostics.Count != 0 ||
                    c.Properties.Keys.Any(key => key is not ("Required" or "AllowZeroLength" or "Caption" or "Description")))))
                throw new NotSupportedException("Unknown property dependencies prevent a destructive schema change.");
        }

        private void BindNewTables(AccessDocument candidate) {
            if (_newTables.Count == 0) return;
            var bindings = _newTables.Select(table => {
                var physical = candidate.Tables[table.Name];
                if (physical.RowCount != table.RowCount || physical.Indexes.Count != table.Indexes.Count ||
                    !physical.Columns.Select(c => (c.Name, c.DataType)).SequenceEqual(table.Columns.Select(c => (c.Name, c.DataType))))
                    throw new InvalidDataException("A new native table did not retain its schema or row count.");
                var record = candidate.Catalog.Single(e => e.NativeType == 1 && e.Name == table.Name);
                return (table, physical, entry: CopyCatalogEntry(record));
            }).ToArray();
            foreach (var binding in bindings) {
                var table = binding.table;
                table.NativeDefinitionPage = binding.physical.NativeDefinitionPage;
                table.NativeProperties = binding.physical.NativeProperties;
                for (int i = 0; i < table.Columns.Count; i++)
                    table.Columns[i].Properties = binding.physical.Columns[i].Properties;
                table.Columns.CatalogStatus = table.Indexes.CatalogStatus = AccessCatalogStatus.Decoded;
                table.Rows.Clear();
                Catalog.Items.Add(binding.entry);
            }
        }

        private AccessCatalogEntry CopyCatalogEntry(AccessCatalogEntry entry) =>
            new AccessCatalogEntry(this, entry.Name, entry.NativeType, entry.Flags) {
                NativeId = entry.NativeId, NativeParentId = entry.NativeParentId, NativeRecord = entry.NativeRecord,
                Owner = entry.Owner, NativePayloads = entry.NativePayloads, Diagnostics = entry.Diagnostics
            };
    }
}
