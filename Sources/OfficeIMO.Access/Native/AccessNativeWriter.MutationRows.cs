using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        /// <summary>Appends native rows and marks removed root rows without moving any surviving row identity.</summary>
        internal void MutateApplicationRows(AccessNativeDatabase database, AccessNativeTable table,
            IReadOnlyList<object?[]> additions, ISet<uint> removals, IReadOnlyDictionary<uint, string>? renamedRows = null, long? rowLimit = null) {
            MutateRows(database, table, additions, removals, rowLimit ?? database.MaxCatalogObjects, renamedRows: renamedRows);
        }

        private void MutateRows(AccessNativeDatabase database, AccessNativeTable table, IReadOnlyList<object?[]> additions,
            ISet<uint> removals, long limit, IReadOnlyDictionary<uint, string>? renamedRows = null,
            IReadOnlyDictionary<uint, object?[]>? editedRows = null, AccessNativeColumn? resourceKey = null,
            AccessNativeColumn? resourceFileName = null, string limitName = nameof(AccessLoadOptions.MaxCatalogObjects)) {
            if (additions.Count == 0 && removals.Count == 0 && (renamedRows == null || renamedRows.Count == 0)
                && (editedRows == null || editedRows.Count == 0)) return;
            if (limit < 1 || table.RowCount + additions.Count - removals.Count > limit)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Access, limitName, limit, message: "Native Access rows exceed their qualified row limit.");
            Column[] columns = MutationColumns(table);
            if (resourceFileName != null) columns[table.Columns.IndexOf(resourceFileName)].IsResourceFileName = true;
            // The ACE resource parent uses an indexed Int32 key in its fixed
            // row data, with a separate complex AutoNumber counter at byte 28.
            if (resourceKey != null) {
                int ordinal = table.Columns.IndexOf(resourceKey);
                columns[ordinal] = new Column(resourceKey.Name, 4, 4, variable: false);
            }
            var live = new HashSet<uint>();
            var updated = new Dictionary<uint, object?[]>();
            var replacements = new List<(int Page, int Slot, byte[] Bytes, int Growth, uint Root)>();
            using (var cursor = new AccessNativeRowCursor(table, _cancellation, rowLimit: limit))
                while (cursor.Read(_cancellation)) {
                    uint pointer = cursor.CurrentPointer;
                    live.Add(pointer);
                    if (editedRows != null && editedRows.TryGetValue(pointer, out object?[]? edit)) {
                        if (removals.Contains(pointer)) throw new InvalidDataException("A native row cannot be updated and removed together.");
                        replacements.Add(BuildUserRowReplacement(database, pointer, columns, edit));
                        updated.Add(pointer, edit);
                    }
                    if (renamedRows == null || !renamedRows.TryGetValue(cursor.CurrentPointer, out string? name)) continue;
                    AccessNativeColumn column = table.Columns.Single(x => x.Name.Equals("Name", StringComparison.OrdinalIgnoreCase));
                    object?[] values = new object?[columns.Length];
                    foreach (AccessNativeColumn indexed in table.Indexes.SelectMany(x => x.Columns).Distinct()) {
                        int ordinal = table.Columns.IndexOf(indexed); values[ordinal] = cursor.GetValue(ordinal, _cancellation);
                    }
                    values[table.Columns.IndexOf(column)] = name; updated.Add(cursor.CurrentPointer, values);
                    database.Row(checked((int)(cursor.CurrentPointer >> 8)), (int)(cursor.CurrentPointer & 255), true, _cancellation, out uint physical);
                    if (I32(database.Page(checked((int)(physical >> 8)), 1), 4) != table.DefinitionPage)
                        throw new InvalidDataException("A native renamed row overflows outside its table.");
                    ReplaceDataRow(table, checked((int)(physical >> 8)), (int)(physical & 255), cursor.Current.ReplacePayload(column, AccessNativeBinary.Unicode.GetBytes(name)), root: pointer);
                }
            if (renamedRows != null && (updated.Count != renamedRows.Count || renamedRows.Keys.Any(removals.Contains)))
                throw new InvalidDataException("Native renamed application rows are missing or conflict with deletion.");
            if (editedRows != null && updated.Count != editedRows.Count)
                throw new InvalidDataException("An edited native row is not live in its table.");
            // Shrinking records first lets an expanding neighbour on the same page use the released space.
            foreach (var replacement in replacements.OrderBy(row => row.Growth)) {
                _cancellation.ThrowIfCancellationRequested();
                ReplaceDataRow(table, replacement.Page, replacement.Slot, replacement.Bytes, root: replacement.Root);
            }
            if (removals.Any(x => !live.Contains(x))) throw new InvalidDataException("A removed native row is not live in its table.");
            foreach (uint id in removals) {
                int page = checked((int)(id >> 8)), offset = 14 + (int)(id & 255) * 2;
                U16(_pages[page], offset, (ushort)(AccessNativeBinary.U16(_pages[page], offset) | 0x8000));
            }
            var pages = new List<int>(); var rowIds = new List<uint>();
            int current = -1, occupied = 14; var rows = new List<byte[]>();
            foreach (object?[] values in additions) {
                _cancellation.ThrowIfCancellationRequested();
                if (values.Length != columns.Length) throw new ArgumentException("Native row values disagree with their schema.", nameof(additions));
                byte[] row = Row(columns, values);
                if (row.Length > 4060) throw new NotSupportedException("A new native row exceeds its qualified page capacity.");
                if (current < 0 || rows.Count == 255 || occupied + row.Length + 2 > PageSize) {
                    if (current >= 0) _pages[current] = DataPage(table.DefinitionPage, rows);
                    current = Allocate(); pages.Add(current); rows.Clear(); occupied = 14;
                }
                rowIds.Add(checked(((uint)current << 8) | (uint)rows.Count)); rows.Add(row); occupied += row.Length + 2;
            }
            if (current >= 0) _pages[current] = DataPage(table.DefinitionPage, rows);
            foreach (Column column in columns) FlushLongValues(column);
            UpdateMutationIndexes(database, table, additions, rowIds, removals, columns, updated, limit,
                verifyIntegerPrimaryKey: editedRows != null);
            if (!_mutationRowPages.TryGetValue(table, out List<int>? addedPages)) _mutationRowPages.Add(table, addedPages = new List<int>());
            addedPages.AddRange(pages);
            addedPages.AddRange(replacements.Select(row => row.Page));
            UpdateMutationTableMaps(database, table);
            ReplaceDefinitionPointer(database, table.DefinitionPage, 16, checked((uint)(table.RowCount + additions.Count - removals.Count)));
            for (int i = 0; i < columns.Length; i++) {
                if (columns[i].LongPages.Count != 0) {
                    if (!_mutationLongPages.TryGetValue(table.Columns[i], out List<int>? values)) _mutationLongPages.Add(table.Columns[i], values = new List<int>());
                    values.AddRange(columns[i].LongPages); UpdateLongMap(database, table, table.Columns[i]);
                }
                if ((table.Columns[i].Flags & 4) != 0 && additions.Count != 0) {
                    if (columns[i].Type != 4) throw new NotSupportedException("Native row creation does not qualify this AutoNumber field type.");
                    int offset = table.Columns[i] == resourceKey ? 28 : 20;
                    int maximum = Math.Max(I32(database.Page(table.DefinitionPage, 2), offset), additions.Max(row => Convert.ToInt32(row[i])));
                    ReplaceDefinitionPointer(database, table.DefinitionPage, offset, unchecked((uint)maximum));
                }
            }
            WriteMutationGlobalMaps(database);
        }

        /// <summary>Retains the native owned/free map pair while adding new data and overflow pages.</summary>
        private void UpdateMutationTableMaps(AccessNativeDatabase database, AccessNativeTable table) {
            List<int> added = _mutationRowPages[table];
            byte[] owned = UsageMap(database.OwnedPages(table.OwnedPages, _cancellation).Concat(added).Distinct());
            byte[] free = UsageMap(database.OwnedPages(table.FreePages, _cancellation).Concat(added).Distinct()
                .Where(p => _pages[p][0] == 1 && I32(_pages[p], 4) == table.DefinitionPage && AccessNativeBinary.U16(_pages[p], 12) < 255 && AccessNativeBinary.U16(_pages[p], 2) > 2));
            int mapPage = Allocate(); _pages[mapPage] = DataPage(0, new[] { owned, free });
            ReplaceDefinitionPointer(database, table.DefinitionPage, 55, checked((uint)mapPage << 8));
            ReplaceDefinitionPointer(database, table.DefinitionPage, 59, checked(((uint)mapPage << 8) | 1));
        }

        private static Column[] MutationColumns(AccessNativeTable table) {
            ValidateDenseRowCoordinates(table);
            return table.Columns.Select(source => new Column(source.Name, source.Type, source.Size, source.Variable) {
                Precision = source.Precision, Scale = source.Scale
            }).ToArray();
        }

        private static int ValidateDenseRowCoordinates(AccessNativeTable table) {
            if (table.MaxColumns != table.Columns.Count || table.MaxVariableColumns != table.Columns.Count(column => column.Variable))
                throw new NotSupportedException("Native row editing does not qualify dropped or sparse field coordinates.");
            int fixedOffset = 0;
            int variable = 0;
            for (int i = 0; i < table.Columns.Count; i++) {
                AccessNativeColumn column = table.Columns[i];
                if (column.Number != i || column.Calculated || (column.Variable && column.VariableIndex != variable++) ||
                    (!column.Variable && column.Type != 1 && column.FixedOffset != fixedOffset))
                    throw new NotSupportedException("The native row schema has unqualified field coordinates.");
                if (!column.Variable && column.Type != 1) fixedOffset = checked(fixedOffset + column.Size);
            }
            return fixedOffset;
        }
    }
}
