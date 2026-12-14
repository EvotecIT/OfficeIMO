using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        // Preserve the definition page (also the catalog ID), index IDs, field coordinates,
        // property maps and long-value chains. Only the column list and row layouts grow.
        internal void AddColumn(AccessNativeTable table, AccessColumn field) {
            ValidateName(field.Name);
            Column column = CreateColumn(field);
            if (column.AutoNumber || column.Type is 11 or 12 or 16)
                throw new NotSupportedException("Adding this field requires separate counter, long-value or precision metadata.");
            int fixedWidth = ValidateDenseRowCoordinates(table);
            AccessNativeDatabase database = table.Database;
            int extraFixed = column.Variable || column.Type == 1 ? 0 : column.Size;
            int variables = table.MaxVariableColumns + (column.Variable ? 1 : 0);
            int minimum = 2 + (table.Columns.Count + 8) / 8 + fixedWidth + extraFixed + (variables > 0 ? 4 + 2 * variables : 0);
            if (minimum > 4060) throw new NotSupportedException("The enlarged schema exceeds the native row capacity.");
            var layout = database.Layout;
            var definition = database.DefinitionBytes(table.DefinitionPage, _cancellation);
            int physical = I32(definition, layout.TablePhysicalIndexes);
            int count = table.Columns.Count;
            int names = checked(layout.TableHeaderSize + physical * layout.IndexStatisticsSize + count * layout.ColumnSize);
            int tail = names;
            for (int i = 0; i < count; i++) tail = checked(tail + 2 + AccessNativeBinary.U16(definition, tail));
            byte[] name = Unicode.GetBytes(field.Name);
            int length = checked(definition.Length + layout.ColumnSize + 2 + name.Length);
            if (tail > definition.Length)
                throw new InvalidDataException("The enlarged table definition exceeds the metadata limit.");
            if (length > database.MaxMetadataBytes)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Access, nameof(AccessLoadOptions.MaxMetadataBytes), database.MaxMetadataBytes, length, "The enlarged table definition exceeds the metadata limit.");
            using var content = new MemoryStream(length);
            using var writer = new BinaryWriter(content, Unicode, leaveOpen: true);
            byte[] original = definition.ToArray();
            writer.Write(original, 8, names - 8);
            WriteColumnDefinition(writer, column, count, table.MaxVariableColumns, fixedWidth, false);
            writer.Write(original, names, tail - names);
            writer.Write((short)name.Length);
            writer.Write(name);
            writer.Write(original, tail, original.Length - tail);
            byte[] body = content.ToArray();
            U32(body, 0, (uint)length);
            U16(body, layout.TableMaxColumns - 8, (ushort)(count + 1));
            U16(body, layout.TableColumnCount - 8, (ushort)(count + 1));
            if (column.Variable) U16(body, layout.TableMaxVariableColumns - 8, (ushort)(table.MaxVariableColumns + 1));
            WriteDefinition(table.DefinitionPage, body);

            var pages = new HashSet<int>(database.OwnedPages(table.OwnedPages, _cancellation));
            var changed = new HashSet<int>();
            var seen = new HashSet<uint>();
            using var rows = new AccessNativeRowCursor(table, _cancellation);
            while (rows.Read(_cancellation)) {
                uint id = rows.CurrentPointer;
                database.Row((int)(id >> 8), (int)(id & 255), true, _cancellation, out uint bodyId);
                int page = (int)(bodyId >> 8);
                if (!pages.Contains(page) || I32(database.Page(page, 1), 4) != table.DefinitionPage || !seen.Add(bodyId))
                    throw new InvalidDataException("A row has a foreign or aliased body.");
                byte[] row = rows.Current.ExtendLayout(fixedWidth, extraFixed, column.Variable);
                ReplaceDataRow(table, page, (int)(bodyId & 255), row, root: id);
                changed.Add(page);
            }
            if (!_mutationRowPages.TryGetValue(table, out var added)) _mutationRowPages.Add(table, added = new List<int>());
            added.AddRange(changed);
            UpdateMutationTableMaps(database, table);
            WriteMutationGlobalMaps(database);
        }
    }
}
