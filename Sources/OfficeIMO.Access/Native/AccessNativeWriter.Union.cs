namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        // A UNION stores SQL fragments in MSysQueries instead of table and column records.
        // Resolve only the exact two plain projections emitted by the typed writer.
        internal static AccessUnion RequireCanonicalUnion(AccessDocument document, AccessQueryDefinition query) {
            NotSupportedException Unsupported() => new NotSupportedException($"Query '{query.Name}' is not a canonical two-branch UNION.");
            if (!query.HasSql || query.NativeFlags != 0x80 || query.NativeRecords.Count is < 6 or > 261) throw Unsupported();
            var parts = query.NativeRecords.Where(r => r.Attribute == 5).ToArray();
            if (parts.Length != 2) throw Unsupported();
            var left = Projection(parts[0].Expression, "] ");
            var right = Projection(parts[1].Expression, "]");
            var union = new AccessUnion(left, right, query.NativeRecords.Any(r => r.Attribute == 3 && r.Flag == 1));
            foreach (var sort in query.NativeRecords.Where(r => r.Attribute == 11)) {
                var field = left.Columns.FirstOrDefault(c => $"[{c.Name}]" == sort.Expression);
                if (field == null || union.Order.Keys.Any(k => k.Field == field)) throw Unsupported();
                union = union.Order.Keys.Count == 0 ? union.OrderBy(field, sort.Name1 == "d") : union.ThenBy(field, sort.Name1 == "d");
            }
            VerifyRecords(query, union);
            return union;

            AccessSelect Projection(string? sql, string end) {
                const string start = "SELECT [";
                const string from = "]\nFROM [";
                if (sql == null || sql.Length > 36000 || !sql.StartsWith(start, StringComparison.Ordinal) ||
                    !sql.EndsWith(end, StringComparison.Ordinal)) throw Unsupported();
                int split = sql.IndexOf(from, start.Length, StringComparison.Ordinal);
                if (split < 0) split = sql.IndexOf("] FROM [", start.Length, StringComparison.Ordinal);
                int offset = split + from.Length;
                int length = sql.Length - end.Length - offset;
                if (split < start.Length || length is < 1 or > 64) throw Unsupported();
                string name = sql.Substring(offset, length);
                ValidateName(name);
                var table = document.Tables.FirstOrDefault(t => t.Name == name);
                if (table == null || table.IsLinked || table.IsSystem) throw Unsupported();
                // Split only at adjacent bracketed identifiers. Commas inside names are literal.
                var identifiers = sql.Substring(start.Length, split - start.Length)
                    .Split(new[] { "], [" }, StringSplitOptions.None);
                if (identifiers.Length > 255) throw Unsupported();
                var fields = table.Columns.ToDictionary(c => name + "].[" + c.Name, StringComparer.Ordinal);
                var columns = new AccessColumn[identifiers.Length];
                for (int i = 0; i < columns.Length; i++) {
                    if (!fields.TryGetValue(identifiers[i], out var column)) throw Unsupported();
                    ValidateName(column.Name);
                    columns[i] = column;
                }
                return new AccessSelect(columns);
            }
        }
    }
}
