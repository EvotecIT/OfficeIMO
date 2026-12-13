namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        internal void ChangeQueryNavigation(AccessNativeDatabase database, int id, string? previous, string? name) {
            AccessNativeTable Navigation(string suffix) {
                string table = "MSysNavPane" + suffix;
                return database.Definition(database.Document.SystemTables[table].NativeDefinitionPage!.Value, table, default);
            }
            uint Find(AccessNativeTable table, string key, int value, params (string Name, object? Value)[] required) {
                int Field(string field) {
                    int ordinal = table.Columns.FindIndex(c => c.Name == field);
                    if (ordinal < 0) throw new NotSupportedException("Unrecognized navigation table.");
                    return ordinal;
                }
                int ordinal = Field(key);
                uint? result = null;
                using var rows = new AccessNativeRowCursor(table, default, rowLimit: database.MaxCatalogObjects);
                while (rows.Read(default)) {
                    if (!Equals(rows.GetValue(ordinal, default), value)) continue;
                    if (result.HasValue || required.Any(pair => !Equals(rows.GetValue(Field(pair.Name), default), pair.Value)))
                        throw new NotSupportedException("The navigation object has an ambiguous identity, name or type.");
                    result = rows.CurrentPointer;
                }
                return result ?? throw new NotSupportedException("A required navigation entry is missing.");
            }
            var objects = Navigation("ObjectIDs");
            var mappings = Navigation("GroupToObjects");
            var categories = Navigation("GroupCategories");
            var navigation = QueryNavigation.Read(categories, Navigation("Groups"), id,
                renaming: previous != null && name != null);
            if (previous == null) {
                MatchingRows(objects, "Id", id, 0);
                MatchingRows(mappings, "ObjectID", id, 0);
                var item = CatalogValues(objects, new Dictionary<string, object?> {
                    ["Id"] = id, ["Name"] = name, ["Type"] = 5
                });
                int position = 0;
                int group = mappings.Columns.FindIndex(c => c.Name == "GroupID");
                int order = mappings.Columns.FindIndex(c => c.Name == "Position");
                if (group < 0 || order < 0) throw new NotSupportedException("Unrecognized navigation fields.");
                using (var rows = new AccessNativeRowCursor(mappings, default, rowLimit: database.MaxCatalogObjects))
                    while (rows.Read(default)) {
                        if (!Equals(rows.GetValue(group, default), navigation.DefaultGroup)) continue;
                        if (rows.GetValue(order, default) is not int value || value < 0 || value == int.MaxValue)
                            throw new NotSupportedException("Unqualified navigation ordering.");
                        position = Math.Max(position, value + 1);
                    }
                int key = NextAutoNumber(mappings);
                MatchingRows(mappings, "Id", key, 0);
                var link = CatalogValues(mappings, new Dictionary<string, object?> {
                    ["Id"] = key, ["ObjectID"] = id, ["GroupID"] = navigation.DefaultGroup, ["Position"] = position, ["Icon"] = 0, ["Flags"] = 0
                });
                MutateApplicationRows(database, objects, new[] { item }, new HashSet<uint>());
                MutateApplicationRows(database, mappings, new[] { link }, new HashSet<uint>());
                return;
            }
            uint record = Find(objects, "Id", id, ("Name", previous), ("Type", 5));
            var links = navigation.FindLinks(mappings, id, removing: name == null);
            if (name == null) {
                MutateRows(database, categories, Array.Empty<object?[]>(), new HashSet<uint>(), database.MaxCatalogObjects,
                    editedRows: navigation.ClearSelections(categories, _cancellation));
                MutateApplicationRows(database, mappings, Array.Empty<object?[]>(), links);
                MutateApplicationRows(database, objects, Array.Empty<object?[]>(), new HashSet<uint> { record });
            } else {
                MutateApplicationRows(database, objects, Array.Empty<object?[]>(), new HashSet<uint>(),
                    new Dictionary<uint, string> { [record] = name });
            }
        }

        // Access adds empty application groups and navigation tables on first design save.
        // This profile is for saved query edits only, never for catalog reconstruction.
        private sealed class DesktopQueryCatalog {
            private const int StorageSid = 0x10000;
            private readonly HashSet<string> _groups = new HashSet<string>(ApplicationGroups, StringComparer.Ordinal);
            private readonly HashSet<string> _tables = new HashSet<string>(StringComparer.Ordinal) {
                "MSysAccessStorage", "MSysNavPaneGroupCategories", "MSysNavPaneGroups",
                "MSysNavPaneGroupToObjects", "MSysNavPaneObjectIDs"
            };
            private readonly List<(int, int, int, bool)> _permissions = new();
            private byte[]? _storageSid;

            internal bool Accept(AccessCatalogEntry entry) {
                int id = entry.NativeId;
                if (entry.NativeType == 3 && entry.NativeParentId == 0x0f000000 && entry.Flags == 0 && _groups.Remove(entry.Name)) {
                    foreach (int principal in new[] { 0x102, 0x103, 0x402, StorageSid })
                        _permissions.Add((id, principal, 1048575, true));
                    return true;
                }
                if (entry.NativeType != 1 || entry.NativeParentId != 0x0f000001 || entry.Flags != 10 || !_tables.Remove(entry.Name))
                    return false;
                bool storage = entry.Name == "MSysAccessStorage";
                _permissions.Add((id, 0x103, storage ? 1048575 : 393216, false));
                _permissions.Add((id, 0x102, storage ? 1048575 : 244, false));
                _permissions.Add((id, StorageSid, storage ? 1048575 : 64, false));
                return true;
            }

            internal void AddPermissions(HashSet<(int, int, int, bool)> expected) {
                if (_groups.Count != 0 || _tables.Count != 0)
                    throw new NotSupportedException("The Access desktop catalog is incomplete.");
                // Access replaces the Tables container owner entry with an inheritable one.
                expected.Remove((0x0f000001, 0x103, 393217, false));
                expected.Add((0x0f000001, 0x103, 1048319, true));
                expected.UnionWith(_permissions);
                expected.Add((2, StorageSid, 64, false));
                expected.Add((3, StorageSid, 84, false));
            }

            // The producer-specific identifier stays opaque. All occurrences must agree
            // and the complete original permission rows must survive byte for byte.
            internal int StoragePrincipal(byte[] sid) {
                _storageSid ??= sid;
                if (!_storageSid.SequenceEqual(sid)) throw new NotSupportedException("Multiple desktop storage principals.");
                return StorageSid;
            }
        }
    }
}
