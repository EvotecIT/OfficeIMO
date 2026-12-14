namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        internal void ReplaceTable(AccessNativeTable original, AccessTable model, AccessColumn field, string? name) {
            var database = original.Database;
            Table table = CreateTable(model, preserveStoredEmptyText: true, definitionPage: original.DefinitionPage);
            WriteTable(table);
            if (field.Name != name && field.Table.NativeProperties != null &&
                ChangeFieldMap(field.Table.NativeProperties.GetBytes(), field.Name, name) is byte[] map) {
                var catalog = database.Definition(2, "MSysObjects", _cancellation);
                uint record = MatchingRows(catalog, "Id", original.DefinitionPage, 1).Single();
                var properties = catalog.Columns.Single(c => c.Name == "LvProp");
                ReplaceBinaryValues(catalog, properties, new Dictionary<uint, byte[]> { [record] = map }, BinaryEdit.Set);
            }
            WriteMutationGlobalMaps(database);
        }

        internal void AddTables(AccessNativeDatabase database, IEnumerable<AccessTable> models) {
            var additions = new List<(int Id, string Name, byte[]? Properties)>();
            foreach (var model in models) {
                if (model.Rows.Count > database.MaxRows) throw new OfficeLimitExceededException(OfficeLimitOwners.Access, "MaxRows", database.MaxRows, message: "A new table exceeds MaxRows.");
                Table table = CreateTable(model);
                WriteTable(table);
                additions.Add((table.DefinitionPage, table.Name, ColumnProperties(table)));
            }
            AddCatalogEntries(database, additions, objectType: 1);
        }

        private void AddCatalogEntries(AccessNativeDatabase database, List<(int Id, string Name, byte[]? Properties)> entries,
            short objectType, int flags = 0) {
            bool relationship = objectType == 8;
            // DAO creates desktop queries with the inheritable owner rights of the Tables container.
            int ownerRights = objectType == 5 && database.Document.ApplicationStreams.Count != 0 ? 1048319 : 983294;
            var objects = database.Definition(2, "MSysObjects", _cancellation);
            var permissions = database.Definition(3, "MSysACEs", _cancellation);
            var records = new List<object?[]>();
            var grants = new List<object?[]>();
            byte[] mask = SidMask(_pages[0], out double timestamp);
            byte[] Principal(int sid) => new[] { (byte)(mask[0] ^ (byte)sid), (byte)(mask[1] ^ (byte)(sid >> 8)) };
            foreach (var entry in entries) {
                records.Add(CatalogValues(objects, new Dictionary<string, object?> {
                    ["Id"] = entry.Id, ["Name"] = entry.Name, ["ParentId"] = relationship ? 0x0f000003 : 0x0f000001,
                    ["Type"] = objectType, ["Flags"] = flags, ["Owner"] = Principal(0x103),
                    ["DateCreate"] = timestamp, ["DateUpdate"] = timestamp, ["LvProp"] = entry.Properties
                }));
                foreach (int sid in new[] { 0x103, 0x102 }) {
                    grants.Add(CatalogValues(permissions, new Dictionary<string, object?> {
                        ["ObjectId"] = entry.Id, ["SID"] = Principal(sid), ["FInheritable"] = false,
                        ["ACM"] = sid == 0x103 ? ownerRights : relationship ? 1048575 : 1048319
                    }));
                }
            }
            MutateApplicationRows(database, objects, records, new HashSet<uint>());
            MutateApplicationRows(database, permissions, grants, new HashSet<uint>(), rowLimit: (long)database.MaxCatalogObjects * 16);
        }

        internal void ChangeCatalogEntry(AccessNativeDatabase database, int id, string? name) {
            var catalog = database.Definition(2, "MSysObjects", _cancellation);
            uint record = MatchingRows(catalog, "Id", id, 1).Single();
            if (name != null) {
                ValidateName(name);
                MutateApplicationRows(database, catalog, Array.Empty<object?[]>(), new HashSet<uint>(),
                    new Dictionary<uint, string> { [record] = name });
            } else {
                var permissions = database.Definition(3, "MSysACEs", _cancellation);
                var grants = MatchingRows(permissions, "ObjectId", id, 2);
                MutateApplicationRows(database, catalog, Array.Empty<object?[]>(), new HashSet<uint> { record });
                MutateApplicationRows(database, permissions, Array.Empty<object?[]>(), grants, rowLimit: (long)database.MaxCatalogObjects * 16);
            }
        }

        private HashSet<uint> MatchingRows(AccessNativeTable table, string column, object value, int expected) {
            var matches = new HashSet<uint>();
            int ordinal = table.Columns.FindIndex(c => c.Name == column);
            if (ordinal < 0) throw new InvalidDataException("A system field is missing.");
            using var cursor = new AccessNativeRowCursor(table, _cancellation, rowLimit: (long)table.Database.MaxCatalogObjects * 16);
            while (cursor.Read(_cancellation))
                if (Equals(cursor.GetValue(ordinal, _cancellation), value)) matches.Add(cursor.CurrentPointer);
            if (matches.Count != expected) throw new InvalidDataException("The catalog contains unexpected object references.");
            return matches;
        }

        private static object?[] CatalogValues(AccessNativeTable table, Dictionary<string, object?> fields) {
            var values = new object?[table.Columns.Count];
            foreach (var field in fields) {
                int ordinal = table.Columns.FindIndex(c => c.Name == field.Key);
                if (ordinal < 0) throw new NotSupportedException("An expected catalog field is missing.");
                values[ordinal] = field.Value;
            }
            return values;
        }
    }
}
