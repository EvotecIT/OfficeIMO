namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        internal static AccessTotals ReadTotals(AccessDocument document, IReadOnlyList<AccessQueryRecord> records) {
            NotSupportedException Unsupported() => new NotSupportedException("Unqualified saved totals query.");
            if (records.Count is < 6 or > 259) throw Unsupported();
            var name = records.SingleOrDefault(r => r.Attribute == 5)?.Name1;
            var table = document.Tables.SingleOrDefault(t => t.Name == name && !t.IsLinked && !t.IsSystem) ?? throw Unsupported();
            var key = records.SingleOrDefault(r => r.Attribute == 9)?.Expression;
            var group = table.Columns.SingleOrDefault(c => AccessJoin.Field(c) == key) ?? throw Unsupported();
            var totals = AccessTotals.GroupBy(group);
            var expressions = new Dictionary<string, (AccessColumn Field, AccessTotals.Aggregate Function)>(StringComparer.Ordinal);
            foreach (var function in new[] { AccessTotals.Aggregate.Sum, AccessTotals.Aggregate.Count,
                                             AccessTotals.Aggregate.Min, AccessTotals.Aggregate.Max })
                foreach (var field in table.Columns)
                    expressions.Add(AccessTotals.Expression(field, function), (field, function));
            foreach (var output in records.Where(r => r.Attribute == 6).Skip(1)) {
                if (output.Name1 is not string alias || output.Expression is not string expression || expression.Length > 150)
                    throw Unsupported();
                if (!expressions.TryGetValue(expression, out var measure)) throw Unsupported();
                totals = totals.Add(measure.Field, alias, measure.Function);
            }
            VerifyQueryLayout(document, totals, records);
            return totals;
        }
    }
}
