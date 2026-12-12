namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        // The two table rows and join endpoints must agree, including their order.
        // Match field identities directly instead of interpreting arbitrary SQL.
        internal static AccessJoin ReadJoin(AccessDocument document, IReadOnlyList<AccessQueryRecord> records) {
            NotSupportedException Unsupported() => new NotSupportedException("Unqualified saved join.");
            if (records.Count < 6 || records.Count > 770 + AccessJoin.MaximumKeys) throw Unsupported();
            var joins = records.Where(r => r.Attribute == 7).ToArray();
            if (joins.Length is < 1 or > AccessJoin.MaximumKeys) throw Unsupported();
            AccessTable Table(string? name) => document.Tables.SingleOrDefault(t => t.Name == name && !t.IsLinked && !t.IsSystem)
                ?? throw Unsupported();
            var left = Table(joins[0].Name1);
            var right = Table(joins[0].Name2);
            if (left == right) throw Unsupported();
            (AccessColumn, AccessColumn) Keys(AccessQueryRecord row) {
                if (row.Name1 != left.Name || row.Name2 != right.Name || row.Flag != joins[0].Flag ||
                    row.Expression is not string condition) throw Unsupported();
                var first = left.Columns.SingleOrDefault(c => condition.StartsWith(AccessJoin.Field(c) + " = ", StringComparison.Ordinal))
                    ?? throw Unsupported();
                var second = right.Columns.SingleOrDefault(c => condition == AccessJoin.Field(first) + " = " + AccessJoin.Field(c))
                    ?? throw Unsupported();
                return (first, second);
            }
            var (key, other) = Keys(joins[0]);
            var fields = left.Columns.Concat(right.Columns).ToDictionary(AccessJoin.Field, StringComparer.Ordinal);
            var outputs = records.Where(r => r.Attribute == 6).ToArray();
            var columns = outputs.Select(r => r.Expression != null && fields.TryGetValue(r.Expression, out var column)
                ? column : throw Unsupported()).ToArray();
            var model = joins[0].Flag switch {
                (short)AccessJoin.JoinKind.Inner => AccessJoin.Inner(key, other, columns),
                (short)AccessJoin.JoinKind.Left => AccessJoin.Left(key, other, columns),
                (short)AccessJoin.JoinKind.Right => AccessJoin.Right(key, other, columns),
                _ => throw Unsupported()
            };
            foreach (var row in joins.Skip(1)) {
                var (first, second) = Keys(row);
                model = model.AndOn(first, second);
            }
            for (int i = 0; i < columns.Length; i++)
                if (outputs[i].Name1 is string alias) model = model.As(columns[i], alias);
            foreach (var filter in ReadEqualityFilters(records, fields))
                model = model.WhereEqual(filter.Field, filter.Name);
            foreach (var sort in records.Where(r => r.Attribute == 11)) {
                if (sort.Expression == null || !fields.TryGetValue(sort.Expression, out var field)) throw Unsupported();
                model = model.Order.Keys.Count == 0 ? model.OrderBy(field, sort.Name1 == "d") : model.ThenBy(field, sort.Name1 == "d");
            }
            model.Validate(document);
            var expected = QueryRows(0, model, source: records).OrderBy(r => (byte)r[1]!).ToArray();
            if (expected.Length != records.Count) throw Unsupported();
            int index = 0;
            foreach (var record in records.OrderBy(r => r.Attribute)) {
                var row = expected[index++];
                if (!MatchesQueryRow(record, row, record.Expression) || record.Extra != (int?)row[7]) throw Unsupported();
            }
            return model;
        }
    }
}
