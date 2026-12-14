using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        internal static AccessNativeWriter AddPng(AccessNativeDatabase database, AccessNativeTable resources,
            AccessNativeTable attachments, string name, byte[] encoded, long limit, CancellationToken token,
            out int id, out int parent) {
            // DAO compaction sorts both sets of columns by name and resets empty counters.
            bool compact = resources.Columns.FirstOrDefault()?.Name == "Data";
            if (compact) {
                RequireColumns(resources, ("Data", 18, 7), ("Extension", 10, 2), ("Id", 4, 6), ("Name", 10, 2), ("Type", 10, 2));
                RequireColumns(attachments, ("_Data", 4, 2), ("FileData", 11, 2), ("FileFlags", 4, 3), ("FileName", 10, 2),
                    ("FileTimeStamp", 8, 3), ("FileType", 10, 2), ("FileURL", 12, 2), ("MSysResources_Data", 4, 6));
            } else {
                RequireColumns(resources, ("Id", 4, 6), ("Name", 10, 2), ("Type", 10, 2), ("Extension", 10, 2), ("Data", 18, 7));
                RequireColumns(attachments, ("FileData", 11, 2), ("FileFlags", 4, 3), ("FileName", 10, 2), ("FileTimeStamp", 8, 3),
                    ("FileType", 10, 2), ("FileURL", 12, 2), ("MSysResources_Data", 4, 6), ("_Data", 4, 2));
            }
            RequireIndexes(resources, (1, 137, "Id"), (0, 137, "Data"));
            RequireIndexes(attachments, (1, 137, "MSysResources_Data"), (0, 136, "_Data"), (0, 137, "_Data,FileName"));
            var data = resources.Columns[compact ? 0 : 4];
            int ownerOrdinal = compact ? 0 : 7;
            int idOrdinal = compact ? 7 : 6;
            if (resources.Name != "MSysResources" || resources.Model?.IsSystem != true ||
                data.Variable || data.Size != 4 || data.ComplexDefinition?.ForeignOrdinal != ownerOrdinal ||
                data.ComplexDefinition.Table != attachments || !database.CanDecode(out _))
                throw new NotSupportedException("Unqualified shared resource key layout.");

            id = NextAutoNumber(resources);
            int last = I32(database.Page(resources.DefinitionPage, 2), 28);
            if (last < 0 || last == int.MaxValue) throw new NotSupportedException("Invalid resource attachment counter.");
            parent = last + 1;
            int attachmentId = NextAutoNumber(attachments);
            var ids = new HashSet<int>();
            var owners = new HashSet<int>();
            foreach (var resource in database.Document.Resources) {
                token.ThrowIfCancellationRequested();
                if (resource.NativeId <= 0 || resource.NativeId >= id || !ids.Add(resource.NativeId) ||
                    resource.Data == null || resource.Data.ForeignKey <= 0 || resource.Data.ForeignKey >= parent ||
                    !owners.Add(resource.Data.ForeignKey))
                    throw new InvalidDataException("A resource counter disagrees with the stored rows.");
            }
            ids.Clear();
            using (var rows = new AccessNativeRowCursor(attachments, token)) {
                while (rows.Read(token))
                    if (rows.GetValue(idOrdinal, token) is not int key || key <= 0 || key >= attachmentId || !ids.Add(key) ||
                        rows.GetValue(ownerOrdinal, token) is not int owner || !owners.Contains(owner))
                        throw new InvalidDataException("An attachment counter disagrees with the stored rows.");
            }

            var writer = CopySnapshot(database, limit, token);
            var keep = new HashSet<uint>();
            writer.MutateRows(database, attachments, new[] {
                compact ? new object?[] { parent, encoded, null, name + ".png", null, "png", null, attachmentId }
                    : new object?[] { encoded, null, name + ".png", null, "png", null, attachmentId, parent }
            }, keep, database.MaxRows, resourceFileName: attachments.Columns[compact ? 3 : 2], limitName: nameof(AccessLoadOptions.MaxRows));
            writer.MutateRows(database, resources, new[] {
                compact ? new object?[] { parent, "png", id, name, "img" }
                    : new object?[] { id, name, "img", "png", parent }
            }, keep, database.MaxCatalogObjects, resourceKey: data);
            return writer;
        }

        private static void RequireIndexes(AccessNativeTable table, params (int Type, int Flags, string Fields)[] expected) {
            var indexes = table.Indexes.Select(i => ((int)i.Type, (int)i.Flags, string.Join(",", i.Columns.Select(c => c.Name)))).ToArray();
            if (indexes.Length != expected.Length || expected.Except(indexes).Any() ||
                table.Indexes.Select(i => i.RootPage).Distinct().Count() != expected.Length)
                throw new NotSupportedException("Unqualified shared resource indexes.");
        }

        private static void RequireColumns(AccessNativeTable table, params (string Name, int Type, int Flags)[] expected) {
            if (!table.Columns.Select(c => (c.Name, (int)c.Type, (int)c.Flags)).SequenceEqual(expected))
                throw new NotSupportedException("Unqualified shared resource columns.");
        }
    }
}
