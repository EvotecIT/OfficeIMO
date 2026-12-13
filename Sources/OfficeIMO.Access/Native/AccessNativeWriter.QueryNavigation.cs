namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        // Access reassigns category and group IDs when importing a navigation pane.
        // Object type 1 under the type-0 category identifies the built-in Queries group.
        private sealed class QueryNavigation {
            private readonly Dictionary<int, int> _groupCategories = new();
            private readonly Dictionary<int, int> _removedShortcuts = new();
            private readonly HashSet<int> _selected = new();
            internal int DefaultGroup { get; private set; }

            private static void RequireFields(AccessNativeTable table, params string[] fields) {
                if (!table.Columns.Select(c => c.Name).SequenceEqual(fields))
                    throw new NotSupportedException($"Unrecognized navigation fields in {table.Name}.");
            }

            internal static QueryNavigation Read(AccessNativeTable categories, AccessNativeTable groups, int queryId, bool renaming) {
                RequireFields(categories, "Id", "Name", "Type", "SelectedObjectID", "Filter", "Position", "Flags");
                RequireFields(groups, "Id", "Name", "GroupCategoryID", "ObjectID", "Position", "Object Type Group", "Flags");
                var result = new QueryNavigation();
                var custom = new HashSet<int>();
                var ids = new HashSet<int>();
                int byType = 0;
                using (var rows = new AccessNativeRowCursor(categories, default, rowLimit: categories.Database.MaxCatalogObjects)) {
                    while (rows.Read(default)) {
                        if (rows.GetValue(0, default) is not int id || id <= 0 || !ids.Add(id))
                            throw new NotSupportedException("Invalid navigation category identity.");
                        if (rows.GetValue(3, default) is int selected) result._selected.Add(selected);
                        if (rows.GetValue(2, default) is 0) {
                            if (byType != 0) throw new NotSupportedException("Ambiguous navigation category.");
                            byType = id;
                        } else if (rows.GetValue(2, default) is 4 && rows.GetValue(6, default) is 0) custom.Add(id);
                    }
                }
                // Rename keeps both the object identity and every shortcut identity intact.
                if (byType == 0 || (!renaming && result._selected.Contains(queryId)))
                    throw new NotSupportedException("Missing object type category or selected query.");
                ids.Clear();
                using (var rows = new AccessNativeRowCursor(groups, default, rowLimit: groups.Database.MaxCatalogObjects)) {
                    while (rows.Read(default)) {
                        if (rows.GetValue(0, default) is not int id || id <= 0 || !ids.Add(id) ||
                            rows.GetValue(2, default) is not int category || Equals(rows.GetValue(3, default), queryId))
                            throw new NotSupportedException("Invalid navigation group or direct query reference.");
                        if (rows.GetValue(3, default) is not 0) continue;
                        if (category == byType && rows.GetValue(5, default) is 1) {
                            if (result.DefaultGroup != 0) throw new NotSupportedException("Ambiguous Queries group.");
                            result.DefaultGroup = id;
                        } else if (!custom.Contains(category) || rows.GetValue(5, default) is not -1 ||
                            rows.GetValue(6, default) is not 0 || rows.GetValue(1, default) is not string name || name.Length == 0)
                            continue;
                        result._groupCategories.Add(id, category);
                    }
                }
                if (result.DefaultGroup == 0) throw new NotSupportedException("Missing Queries group.");
                return result;
            }

            internal HashSet<uint> FindLinks(AccessNativeTable mappings, int queryId, bool removing) {
                RequireFields(mappings, "Id", "ObjectID", "GroupID", "Name", "Position", "Icon", "Flags");
                var links = new HashSet<uint>();
                var seen = new HashSet<int>();
                var identities = new HashSet<int>();
                using var rows = new AccessNativeRowCursor(mappings, default, rowLimit: mappings.Database.MaxCatalogObjects);
                while (rows.Read(default)) {
                    if (rows.GetValue(0, default) is not int key || !identities.Add(key))
                        throw new NotSupportedException("Invalid or duplicate navigation shortcut identity.");
                    if (!Equals(rows.GetValue(1, default), queryId)) continue;
                    if (rows.GetValue(2, default) is not int group || !seen.Add(group) ||
                        !_groupCategories.TryGetValue(group, out int category) ||
                        rows.GetValue(6, default) is not 0 || rows.GetValue(4, default) is not int position || position < 0 ||
                        (group == DefaultGroup ? rows.GetValue(3, default) != null :
                            rows.GetValue(5, default) is not int ||
                            rows.GetValue(3, default) is not (null or string)))
                        throw new NotSupportedException("Unqualified or duplicate query shortcut.");
                    if (removing && _selected.Contains(key)) _removedShortcuts.Add(key, category);
                    links.Add(rows.CurrentPointer);
                }
                if (!seen.Contains(DefaultGroup)) throw new NotSupportedException("Missing default query shortcut.");
                return links;
            }

            internal Dictionary<uint, object?[]> ClearSelections(AccessNativeTable categories, CancellationToken cancellation) {
                var edits = new Dictionary<uint, object?[]>();
                if (_removedShortcuts.Count == 0) return edits;
                using var rows = new AccessNativeRowCursor(categories, cancellation, rowLimit: categories.Database.MaxCatalogObjects);
                while (rows.Read(cancellation)) {
                    if (rows.GetValue(3, cancellation) is not int key || !_removedShortcuts.TryGetValue(key, out int category)) continue;
                    if (key <= 0 || !Equals(rows.GetValue(0, cancellation), category) || rows.GetValue(6, cancellation) is not 0 ||
                        categories.Columns[3].Type != 4)
                        throw new NotSupportedException("Cannot clear an ambiguous navigation selection.");
                    var values = new object?[categories.Columns.Count];
                    for (int i = 0; i < values.Length; i++)
                        if (i != 3) values[i] = rows.Current.ValueForUpdate(i, cancellation);
                    edits.Add(rows.CurrentPointer, values);
                }
                return edits;
            }
        }
    }
}
