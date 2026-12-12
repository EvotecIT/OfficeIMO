namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        // Only normalize separators at identifier boundaries. Brackets and control
        // characters are forbidden inside the validated table and field names.
        private static string UnionFragment(string text) {
            if (text.Length > AccessUnion.MaximumFragmentLength) throw new NotSupportedException("Unsupported UNION fragment size.");
            var normalized = text.Replace("] FROM [", "]\nFROM [")
                .Replace("* FROM [", "*\nFROM [")
                .Replace("]\nUNION\nSELECT ", "] UNION SELECT ")
                .Replace("]\nUNION ALL\nSELECT ", "] UNION ALL SELECT ");
            return normalized.EndsWith("]\n", StringComparison.Ordinal)
                ? normalized.Substring(0, normalized.Length - 1) + " " : normalized;
        }

        internal static AccessUnion RequireCanonicalUnion(AccessDocument document, AccessQueryDefinition query) {
            NotSupportedException Unsupported() => new NotSupportedException($"Query '{query.Name}' is not a canonical UNION.");
            if (!query.HasSql || query.NativeFlags != 0x80 || query.NativeRecords.Count is < 6 or > 261) throw Unsupported();
            var parts = query.NativeRecords.Where(r => r.Attribute == 5).ToArray();
            if (parts.Length != 2) throw Unsupported();
            var prefix = UnionFragment(parts[0].Expression ?? throw Unsupported());
            if (!prefix.EndsWith("] ", StringComparison.Ordinal)) throw Unsupported();
            var fragments = prefix.Substring(0, prefix.Length - 2).Split(new[] { "] UNION " }, StringSplitOptions.None);
            if (fragments.Length >= AccessUnion.MaximumBranches) throw Unsupported();
            var branches = new (AccessSelect Projection, bool All)[fragments.Length + 1];
            for (int i = 0; i < fragments.Length; i++) {
                bool all = i > 0 && fragments[i].StartsWith("ALL ", StringComparison.Ordinal);
                branches[i] = (Projection(fragments[i].Substring(all ? 4 : 0) + "]"), all);
            }
            branches[fragments.Length] = (Projection(UnionFragment(parts[1].Expression ?? throw Unsupported())),
                query.NativeRecords.Any(r => r.Attribute == 3 && r.Flag == 1));
            var union = new AccessUnion(branches, AccessQueryOrder.Empty);
            foreach (var sort in query.NativeRecords.Where(r => r.Attribute == 11)) {
                if (int.TryParse(sort.Expression, System.Globalization.NumberStyles.None,
                    System.Globalization.CultureInfo.InvariantCulture, out int ordinal)) {
                    if (ordinal < 1 || ordinal > union.First.Columns.Length ||
                        union.Order.Keys.Any(k => k.Field == union.First.Columns[ordinal - 1])) throw Unsupported();
                    union = union.Order.Keys.Count == 0 ? union.OrderByOrdinal(ordinal, sort.Name1 == "d")
                        : union.ThenByOrdinal(ordinal, sort.Name1 == "d");
                    continue;
                }
                var field = union.First.Columns.FirstOrDefault(c => $"[{union.First.Alias(c) ?? c.Name}]" == sort.Expression);
                if (field == null || union.Order.Keys.Any(k => k.Field == field)) throw Unsupported();
                union = union.Order.Keys.Count == 0 ? union.OrderBy(field, sort.Name1 == "d") : union.ThenBy(field, sort.Name1 == "d");
            }
            VerifyRecords(query, union);
            return union;

            AccessSelect Projection(string sql) {
                const string start = "SELECT ";
                const string from = "\nFROM [";
                if (!sql.StartsWith(start, StringComparison.Ordinal) ||
                    !sql.EndsWith("]", StringComparison.Ordinal)) throw Unsupported();
                int split = sql.IndexOf(from, start.Length, StringComparison.Ordinal);
                int offset = split + from.Length;
                int length = sql.Length - 1 - offset;
                if (split < start.Length || length is < 1 or > 64) throw Unsupported();
                string name = sql.Substring(offset, length);
                ValidateName(name);
                var table = document.Tables.FirstOrDefault(t => t.Name == name);
                if (table == null || table.IsLinked || table.IsSystem) throw Unsupported();
                string output = sql.Substring(start.Length, split - start.Length);
                if (output == "*") return AccessSelect.All(table);
                if (QualifiedWildcard(table, output) is AccessSelect wildcard) return wildcard;
                if (output.Length < 3 || output[0] != '[' || output[output.Length - 1] != ']') throw Unsupported();
                // Split only at adjacent bracketed identifiers. Commas inside names are literal.
                var identifiers = output.Substring(1, output.Length - 2)
                    .Split(new[] { "], [" }, StringSplitOptions.None);
                if (identifiers.Length > 255) throw Unsupported();
                var outputs = new (string Expression, string? Alias)[identifiers.Length];
                for (int i = 0; i < identifiers.Length; i++) {
                    string item = "[" + identifiers[i] + "]";
                    int separator = item.IndexOf(" AS [", StringComparison.Ordinal);
                    outputs[i] = separator < 0 ? (item, null)
                        : (item.Substring(0, separator), item.Substring(separator + 5, item.Length - separator - 6));
                }
                return ReadProjection(table, outputs);
            }
        }
    }
}
