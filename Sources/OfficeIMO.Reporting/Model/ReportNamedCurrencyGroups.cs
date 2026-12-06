using System.Data;

namespace OfficeIMO.Reporting.Model;

internal readonly record struct ReportDecimalInterval(decimal? Lower, bool IncludeLower, decimal? Upper, bool IncludeUpper) {
    internal bool Contains(decimal value) => (Lower is not decimal lower || value > lower || (IncludeLower && value == lower))
        && (Upper is not decimal upper || value < upper || (IncludeUpper && value == upper));
}

internal sealed record ReportNamedCurrencyGroup(string Label, ReportDecimalInterval Interval);

/// <summary>Assigns each row to the first matching interval in the authored order, followed by the catch-all group.</summary>
internal sealed record ReportNamedCurrencyGroups(IReadOnlyList<ReportNamedCurrencyGroup> Rules, string OtherLabel) {
    internal IEnumerable<(string Key, IEnumerable<DataRow> Rows)> OrderRows(IReadOnlyList<DataRow> rows,
        string field, ReportScope scope, CancellationToken token) {
        var buckets = new List<DataRow>?[Rules.Count + 1];
        foreach (var row in rows) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            int index = FindGroup(ReportScope.Field(row, field), field, scope);
            (buckets[index] ??= new List<DataRow>()).Add(row);
        }
        for (int i = 0; i < buckets.Length; i++) {
            if (buckets[i] is { } bucket) yield return (i == Rules.Count ? OtherLabel : Rules[i].Label, bucket);
        }
    }

    private int FindGroup(object? value, string field, ReportScope scope) {
        if (value is null or DBNull) return Rules.Count;
        if (value is not decimal amount) {
            throw new ReportException("REPORT_GROUP_KEY", field, "The report requires a Currency group key.");
        }
        for (int i = 0; i < Rules.Count; i++) {
            scope.SpendWork(1);
            if (Rules[i].Interval.Contains(amount)) return i;
        }
        return Rules.Count;
    }
}
