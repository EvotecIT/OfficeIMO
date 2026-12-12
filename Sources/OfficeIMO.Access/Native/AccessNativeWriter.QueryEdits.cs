namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        // Decode only the grammar we can reproduce record for record. Normalized SQL alone
        // cannot prove that replacing the underlying rows would preserve unknown attributes.
        internal static AccessSelect RequireCanonicalSelect(AccessDocument document, AccessQueryDefinition query) {
            NotSupportedException Unsupported() => new NotSupportedException($"Query '{query.Name}' is not a canonical local SELECT.");
            var records = query.NativeRecords;
            if (query.NativeFlags != 0 || !query.HasSql || records.Count > 515) throw Unsupported();
            var source = records.FirstOrDefault(r => r.Attribute == 5)?.Name1;
            var table = document.Tables.FirstOrDefault(t => t.Name == source);
            if (table == null || table.IsLinked || table.IsSystem) throw Unsupported();
            var fields = table.Columns.ToDictionary(c => $"[{table.Name}].[{c.Name}]", StringComparer.Ordinal);
            AccessColumn Field(string? text) => text != null && fields.TryGetValue(text, out var field) ? field : throw Unsupported();
            var columns = records.Where(r => r.Attribute == 6).Select(r => Field(r.Expression)).ToArray();
            if (columns.Length == 0 || columns.Distinct().Count() != columns.Length) throw Unsupported();
            var select = new AccessSelect(columns);
            string? predicate = records.FirstOrDefault(r => r.Attribute == 8)?.Expression;
            int offset = 0;
            foreach (var parameter in query.Parameters) {
                if (predicate == null || offset >= predicate.Length) throw Unsupported();
                string suffix = " = [" + parameter.Name + "]";
                int end = predicate.IndexOf(suffix, offset, StringComparison.Ordinal);
                if (end < 0) throw Unsupported();
                select = select.WhereEqual(Field(predicate.Substring(offset, end - offset)), parameter.Name);
                offset = end + suffix.Length + " AND ".Length;
            }
            var sort = records.FirstOrDefault(r => r.Attribute == 11);
            if (sort != null) select = select.OrderBy(Field(sort.Expression), sort.Name1 == "d");
            VerifyRecords(query, select);
            return select;
        }

        internal static void RequireLocalQuery(AccessDocument document, AccessQueryDefinition query) {
            if (query.NativeFlags == 0) {
                RequireCanonicalSelect(document, query);
                return;
            }
            NotSupportedException Unsupported() => new NotSupportedException($"Query '{query.Name}' is not a qualified local definition.");
            var records = query.NativeRecords;
            if (!query.HasSql || records.Count > 9) throw Unsupported();
            var source = records.FirstOrDefault(r => r.Attribute == 5)?.Name1;
            var table = document.Tables.FirstOrDefault(t => t.Name == source);
            if (table == null || table.IsLinked || table.IsSystem) throw Unsupported();
            AccessColumn Field(string? expression) =>
                table.Columns.FirstOrDefault(c => expression == $"[{c.Name}]") ?? throw Unsupported();
            var columns = records.Where(r => r.Attribute == 6).ToArray();
            AccessQuery model;
            if (query.NativeFlags == 0x10 && columns.Length == 3) {
                var count = table.Columns.FirstOrDefault(c => columns[0].Expression == $"Count([{c.Name}])") ?? throw Unsupported();
                model = new AccessCrosstab(Field(columns[1].Expression), Field(columns[2].Expression), count);
            } else if (query.NativeFlags is 0x20 or 0x30 && query.Parameters.Count == (query.NativeFlags == 0x20 ? 1 : 2)) {
                string key = query.Parameters[0].Name;
                var where = records.FirstOrDefault(r => r.Attribute == 8)?.Expression;
                var match = table.Columns.FirstOrDefault(c => where == $"[{table.Name}].[{c.Name}] = [{key}]") ?? throw Unsupported();
                if (query.NativeFlags == 0x20) model = AccessAction.DeleteWhereEqual(match, key);
                else {
                    if (columns.Length != 1) throw Unsupported();
                    var target = table.Columns.FirstOrDefault(c => c.Name == columns[0].Name2) ?? throw Unsupported();
                    model = AccessAction.UpdateWhereEqual(match, key, target, query.Parameters[1].Name);
                }
            } else throw Unsupported();
            model.Validate(document);
            VerifyRecords(query, model);
        }

        private static void VerifyRecords(AccessQueryDefinition query, AccessQuery model) {
            NotSupportedException Unsupported() => new NotSupportedException($"Query '{query.Name}' has unqualified native attributes.");
            var records = query.NativeRecords;
            var expected = QueryRows(0, model).OrderBy(r => (byte)r[1]!).ToArray();
            // Access 16 adds Text(255) and explicit zero extras on design save.
            // Compare each native argument below, including the complete predicate.
            if (expected.Length != records.Count) throw Unsupported();
            int index = 0;
            foreach (var record in records.OrderBy(r => r.Attribute)) {
                var row = expected[index++];
                if (record.Attribute != (byte)row[1]! || record.GetOrderBytes() is not byte[] order ||
                    !order.SequenceEqual((byte[])row[2]!) || record.Name1 != (string?)row[3] ||
                    record.Name2 != (string?)row[4] || record.Expression != (string?)row[5] ||
                    record.Flag != (short?)row[6]) throw Unsupported();
                if (record.Extra != null && model is not AccessSelect) throw Unsupported();
                if (record.Extra != null && !(record.Extra == 0 && record.Attribute is 2 or 5 or 6 or 8 or 11) &&
                    !(record.Extra == 255 && record.Attribute == 2 && record.Flag == 10)) throw Unsupported();
            }
        }

        internal static void VerifyQueryPermissions(AccessNativeDatabase source, AccessNativeDatabase candidate, int? removedId) {
            var permissions = source.Definition(3, "MSysACEs", default);
            using var before = new AccessNativeRowCursor(permissions, default,
                rowLimit: (long)source.MaxCatalogObjects * 16);
            using var after = new AccessNativeRowCursor(candidate.Definition(3, "MSysACEs", default), default,
                rowLimit: (long)candidate.MaxCatalogObjects * 16);
            int owner = permissions.Columns.FindIndex(c => c.Name == "ObjectId");
            while (before.Read(default)) {
                if (removedId.HasValue && Equals(before.GetValue(owner, default), removedId.Value)) continue;
                if (!after.Read(default) || before.CurrentPointer != after.CurrentPointer ||
                    !before.Current.NativeBytes().SequenceEqual(after.Current.NativeBytes()))
                    throw new InvalidDataException("The saved query changed an access-control record.");
            }
            if (after.Read(default)) throw new InvalidDataException("The saved query added an access-control record.");
        }

        internal void AddSavedQuery(AccessNativeDatabase database, int id, string name, AccessQuery definition) {
            ValidateName(name);
            AddCatalogEntries(database, new List<(int, string, byte[]?)> { (id, name, null) }, objectType: 5, flags: definition.Flags);
            ReplaceQueryRows(database, id, definition, 0);
        }

        internal void ReplaceQueryRows(AccessNativeDatabase database, int id, AccessQuery? definition, int expectedCount) {
            var table = database.Definition(4, "MSysQueries", default);
            if (!table.Columns.Select(c => c.Name).SequenceEqual(new[] {
                "ObjectId", "Attribute", "Order", "Name1", "Name2", "Expression", "Flag", "LvExtra" }) ||
                !table.Columns.Select(c => (int)c.Type).SequenceEqual(new[] { 4, 2, 9, 10, 10, 12, 3, 4 }))
                throw new NotSupportedException("Unqualified MSysQueries layout.");
            var removals = new HashSet<uint>();
            using (var rows = new AccessNativeRowCursor(table, default, rowLimit: database.MaxCatalogObjects))
                while (rows.Read(default))
                    if (rows.GetValue(0, default) is int owner && owner == id) removals.Add(rows.CurrentPointer);
            if (removals.Count != expectedCount) throw new InvalidDataException("Saved query rows changed.");
            MutateApplicationRows(database, table, definition == null ? Array.Empty<object?[]>() : QueryRows(id, definition).ToArray(), removals);
        }
    }
}
