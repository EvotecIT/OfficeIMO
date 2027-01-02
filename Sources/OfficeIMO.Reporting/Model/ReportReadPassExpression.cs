using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Materializes a stateful expression in the order received from the data source.</summary>
internal sealed class ReportReadPassExpression(string name, int slots, Func<ReportScope, object?[], CancellationToken, object?> advance)
    : ReportExpression(name) {
    internal object?[] EvaluateSourceRows(DataTable input, ReportScope scope, CancellationToken token) {
        scope.SpendWork((long)input.Rows.Count + slots);
        var values = new object?[input.Rows.Count];
        var state = new object?[slots];
        int index = 0;
        foreach (DataRow row in input.Rows) {
            token.ThrowIfCancellationRequested();
            object? value = advance(scope.WithRecord(row), state, token);
            if (value is double number && (double.IsNaN(number) || double.IsInfinity(number))) {
                throw new ReportException("REPORT_READ_PASS_RANGE", Source, "The read-pass accumulator must remain finite.");
            }
            if (value is not (null or double or string)) {
                throw new ReportException("REPORT_READ_PASS_VALUE", Source, "The read-pass expression requires a Number or String result.");
            }
            values[index++] = value;
        }
        return values;
    }

    internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        return scope.ReadPassValue(this);
    }
}

internal sealed class ReportReadPassValues(IReadOnlyDictionary<ReportReadPassExpression, object?[]> values,
    IReadOnlyList<int>? sourcePositions = null) {
    internal ReportReadPassValues InDisplayOrder(IReadOnlyList<int> positions) => new(values, positions);

    internal bool TryGetValue(ReportReadPassExpression expression, int row, out object? value) {
        value = null;
        if (row < 0 || !values.TryGetValue(expression, out var column)) return false;
        if (sourcePositions is not null) {
            if (row >= sourcePositions.Count) return false;
            row = sourcePositions[row];
        }
        if ((uint)row >= (uint)column.Length) return false;
        value = column[row];
        return true;
    }
}
