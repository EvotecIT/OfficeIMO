namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        internal static void VerifyDesktopCatalog(AccessNativeDatabase source, AccessNativeDatabase candidate) {
            foreach (string name in new[] { "MSysObjects", "MSysNavPaneGroupCategories", "MSysNavPaneGroups",
                "MSysNavPaneGroupToObjects", "MSysNavPaneObjectIDs" }) {
                AccessNativeRowCursor Open(AccessNativeDatabase db) =>
                    new(db.Definition(db.Document.SystemTables[name].NativeDefinitionPage!.Value, name, default),
                        default, rowLimit: db.MaxCatalogObjects);
                using var before = Open(source);
                using var after = Open(candidate);
                while (before.Read(default)) {
                    if (!after.Read(default) || before.CurrentPointer != after.CurrentPointer ||
                        !before.Current.NativeBytes().SequenceEqual(after.Current.NativeBytes()))
                        throw new InvalidDataException($"Query replacement changed a record in {name}.");
                }
                if (after.Read(default)) throw new InvalidDataException($"Query replacement added a record to {name}.");
            }
        }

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
            private readonly HashSet<string> _metadata = new(StringComparer.Ordinal);
            private readonly bool _compound;
            internal bool BeforeProject { get; }

            internal DesktopQueryCatalog(AccessDocument document) {
                BeforeProject = document.IsProjectlessDesktopCatalog;
                if (!BeforeProject) return;
                _metadata.UnionWith(new[] { "SummaryInfo", "UserDefined" });
                if (document.Profile == AccessFormatProfile.Jet4) {
                    _compound = true;
                    _tables.Remove("MSysAccessStorage");
                    _tables.Add("MSysAccessObjects");
                }
            }

            internal bool Accept(AccessCatalogEntry entry) {
                int id = entry.NativeId;
                if (entry.NativeType == -32757 && entry.NativeParentId == 0x0f000002 && entry.Flags == 0 && _metadata.Remove(entry.Name)) {
                    _permissions.Add((id, 0x102, _compound ? 65536 : 1048575, false));
                    return true;
                }
                if (entry.NativeType == 3 && entry.NativeParentId == 0x0f000000 && entry.Flags == 0 && _groups.Remove(entry.Name)) {
                    foreach (int principal in new[] { 0x102, 0x103, 0x402, StorageSid })
                        _permissions.Add((id, principal, 1048575, true));
                    return true;
                }
                bool compound = _compound && entry.Name == "MSysAccessObjects";
                if (entry.NativeType != 1 || entry.NativeParentId != 0x0f000001 || entry.Flags != (compound ? 2 : 10) || !_tables.Remove(entry.Name))
                    return false;
                bool storage = compound || entry.Name == "MSysAccessStorage";
                _permissions.Add((id, 0x103, storage ? 1048575 : 393216, false));
                _permissions.Add((id, 0x102, storage ? 1048575 : 244, false));
                _permissions.Add((id, StorageSid, storage ? 1048575 : BeforeProject ? 393300 : 64, false));
                return true;
            }

            internal void AddPermissions(HashSet<(int, int, int, bool)> expected,
                List<int> tables, List<int> relations, HashSet<int> support) {
                if (_groups.Count != 0 || _tables.Count != 0 || _metadata.Count != 0)
                    throw new NotSupportedException("The Access desktop catalog is incomplete.");
                // Access replaces the Tables container owner entry with an inheritable one.
                expected.Remove((0x0f000001, 0x103, 393217, false));
                expected.Add((0x0f000001, 0x103, 1048319, true));
                expected.UnionWith(_permissions);
                if (!BeforeProject) {
                    expected.Add((2, StorageSid, 64, false));
                    expected.Add((3, StorageSid, 84, false));
                    return;
                }

                // Access 16 NewCurrentDatabase and DAO-created local objects inherit
                // the same opaque desktop principal throughout the catalog.
                expected.Add((2, StorageSid, 393300, false));
                expected.Add((3, StorageSid, 393300, false));
                expected.Add((4, StorageSid, 393236, false));
                expected.Add((5, StorageSid, 393236, false));
                expected.Add((0x10000000, StorageSid, 393230, false));
                expected.Add((0x0f000001, StorageSid, 1048319, true));
                expected.Add((0x0f000003, StorageSid, 1048575, true));
                foreach (int id in tables) {
                    expected.Remove((id, 0x103, 983294, false));
                    expected.Add((id, 0x103, 1048319, false));
                    expected.Add((id, StorageSid, 1048319, false));
                }
                foreach (int id in relations) expected.Add((id, StorageSid, 1048575, false));
                foreach (int id in support) {
                    expected.Add((id, 0x103, 393216, false));
                    expected.Add((id, 0x102, 20, false));
                    expected.Add((id, StorageSid, 393236, false));
                }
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
