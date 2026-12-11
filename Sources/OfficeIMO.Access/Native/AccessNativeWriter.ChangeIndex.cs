using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        internal void ChangeIndex(AccessNativeTable table, AccessIndex model, bool remove) {
            var database = table.Database;
            var layout = database.Layout;
            var definition = database.DefinitionBytes(table.DefinitionPage, _cancellation);
            int physical = I32(definition, layout.TablePhysicalIndexes);
            int logical = table.Indexes.Count;
            if (logical >= 32 && !remove)
                throw new NotSupportedException("The table already has 32 indexes.");
            if (!table.Indexes.Select(i => i.Number).OrderBy(n => n).SequenceEqual(Enumerable.Range(0, logical)))
                throw new NotSupportedException("Index edits require dense logical index numbers.");
            int stats = layout.TableHeaderSize;
            int fields = checked(stats + physical * layout.IndexStatisticsSize);
            int physicalStart = checked(fields + table.Columns.Count * layout.ColumnSize);
            for (int i = 0; i < table.Columns.Count; i++)
                physicalStart = checked(physicalStart + 2 + AccessNativeBinary.U16(definition, physicalStart));
            int logicalStart = checked(physicalStart + physical * layout.PhysicalIndexSize);
            int tail = checked(logicalStart + logical * layout.LogicalIndexSize);
            for (int i = 0; i < logical; i++)
                tail = checked(tail + 2 + AccessNativeBinary.U16(definition, tail));
            if (tail > definition.Length) throw new InvalidDataException("Invalid Access index directory length.");

            AccessNativeIndex? dropped = remove ? table.Indexes.Single(i => i.Name == model.Name) : null;
            int skip = -1;
            Index? added = null;
            uint map = 0;
            if (dropped != null) {
                if (dropped.Type > 1 || table.Indexes.Any(i => i.Type == 2 && i.Number > dropped.Number) ||
                    table.Indexes.Count(i => i.RootPage == dropped.RootPage) != 1)
                    throw new NotSupportedException("Dropping this index would change a shared tree or a relationship coordinate.");
                skip = (dropped.PhysicalDefinitionOffset - physicalStart) / layout.PhysicalIndexSize;
                if (skip < 0 || skip >= physical) throw new InvalidDataException("Invalid physical index number.");
            } else {
                ValidateName(model.Name);
                added = CreateIndex(model);
                foreach (int ordinal in added.Columns) {
                    var column = table.Columns[ordinal];
                    if (column.Calculated || (column.Type == 10 && (column.SortOrder != 1033 || column.SortVersion != 0)))
                        throw new NotSupportedException("This field has no qualified native index collation.");
                }
                var shape = new Table(table.DefinitionPage, table.Name, MutationColumns(table), Array.Empty<object?[]>());
                WriteIndex(shape, added, ReadIndexValues(table, added), bytes => ReserveMutationMetadata(database, bytes));
                int page = Allocate();
                _pages[page] = DataPage(0, new[] { UsageMap(added.Pages) });
                map = checked((uint)page << 8);
            }

            // Only index statistics and directory records change. Retain the column blocks,
            // row identifiers, existing index trees, relationship links and long-value maps.
            byte[] original = definition.ToArray();
            using var content = new MemoryStream();
            using var writer = new BinaryWriter(content, Unicode, leaveOpen: true);
            writer.Write(original, 8, stats - 8);
            void CopyExceptDropped(int start, int size) {
                for (int i = 0; i < physical; i++)
                    if (i != skip) writer.Write(original, start + i * size, size);
            }
            CopyExceptDropped(stats, layout.IndexStatisticsSize);
            if (added != null) { writer.Write(0); writer.Write(added.UniqueCount); writer.Write(0); }
            writer.Write(original, fields, physicalStart - fields);
            CopyExceptDropped(physicalStart, layout.PhysicalIndexSize);
            if (added != null) WritePhysicalIndex(writer, added, map);

            var names = table.Indexes.Where(i => i != dropped).Select(i => i.Name).ToList();
            if (added != null) names.Add(added.Name);
            names.Sort(StringComparer.OrdinalIgnoreCase);
            foreach (var name in names) {
                if (added != null && name == added.Name) {
                    WriteLogicalIndex(writer, added, logical, physical);
                    continue;
                }
                int position = table.Indexes.FindIndex(i => i.Name == name);
                int offset = logicalStart + position * layout.LogicalIndexSize;
                if (dropped != null) {
                    int number = I32(definition, offset + layout.LogicalIndexNumber);
                    int tree = I32(definition, offset + layout.LogicalIndexPhysical);
                    if (number > dropped.Number) U32(original, offset + layout.LogicalIndexNumber, (uint)(number - 1));
                    if (tree > skip) U32(original, offset + layout.LogicalIndexPhysical, (uint)(tree - 1));
                }
                writer.Write(original, offset, layout.LogicalIndexSize);
            }
            foreach (string name in names) {
                byte[] bytes = Unicode.GetBytes(name);
                writer.Write(checked((ushort)bytes.Length));
                writer.Write(bytes);
            }
            writer.Write(original, tail, original.Length - tail);
            byte[] body = content.ToArray();
            if (body.Length + 8 > database.MaxMetadataBytes) throw new InvalidDataException("The changed index definition exceeds the metadata limit.");
            U32(body, 0, (uint)(body.Length + 8));
            U32(body, layout.TableLogicalIndexes - 8, (uint)names.Count);
            U32(body, layout.TablePhysicalIndexes - 8, (uint)(physical + (remove ? -1 : 1)));
            WriteDefinition(table.DefinitionPage, body);
            WriteMutationGlobalMaps(database);
        }

        private IEnumerable<(uint Id, object?[] Values)> ReadIndexValues(AccessNativeTable table, Index index) {
            using var cursor = new AccessNativeRowCursor(table, _cancellation);
            object?[] values = new object?[table.Columns.Count];
            while (cursor.Read(_cancellation)) {
                foreach (int i in index.Columns) values[i] = cursor.GetValue(i, _cancellation);
                yield return (cursor.CurrentPointer, values);
            }
        }
    }
}
