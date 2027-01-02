using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Materializes a stateful numeric expression in the order received from the data source.</summary>
internal sealed class ReportReadPassNumber(string name, int slots, Func<ReportScope, object?[], CancellationToken, object?> advance)
    : ReportExpression(name) {
    internal double?[] EvaluateSourceRows(DataTable input, ReportScope scope, CancellationToken token) {
        scope.SpendWork((long)input.Rows.Count + slots);
        var values = new double?[input.Rows.Count];
        var state = new object?[slots];
        int index = 0;
        foreach (DataRow row in input.Rows) {
            token.ThrowIfCancellationRequested();
            object? value = advance(scope.WithRecord(row), state, token);
            if (value is double number) {
                if (double.IsNaN(number) || double.IsInfinity(number)) {
                    throw new ReportException("REPORT_READ_PASS_RANGE", Source, "The read-pass accumulator must remain finite.");
                }
                values[index] = number;
            } else if (value is not null) {
                throw new ReportException("REPORT_READ_PASS_VALUE", Source, "The read-pass accumulator requires a Number operand.");
            }
            index++;
        }
        return values;
    }

    internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        return scope.ReadPassValue(this);
    }
}

internal sealed class ReportReadPassValues(IReadOnlyDictionary<ReportReadPassNumber, double?[]> values,
    IReadOnlyList<int>? sourcePositions = null) {
    internal ReportReadPassValues InDisplayOrder(IReadOnlyList<int> positions) => new(values, positions);

    internal bool TryGetValue(ReportReadPassNumber expression, int row, out double? value) {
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
