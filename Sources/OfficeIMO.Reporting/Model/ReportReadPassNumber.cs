using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Materializes a recurring numeric accumulator in the order received from the data source.</summary>
internal sealed class ReportReadPassNumber(string name, Func<ReportScope, CancellationToken, object?> operand)
    : ReportExpression(name) {
    internal double?[] EvaluateSourceRows(DataTable input, ReportScope scope, CancellationToken token) {
        scope.SpendWork(input.Rows.Count);
        var values = new double?[input.Rows.Count];
        double total = 0;
        int index = 0;
        foreach (DataRow row in input.Rows) {
            token.ThrowIfCancellationRequested();
            object? value = operand(scope.WithRecord(row), token);
            if (value is double number) {
                total += number;
                if (double.IsNaN(total) || double.IsInfinity(total)) {
                    throw new ReportException("REPORT_READ_PASS_RANGE", Source, "The read-pass accumulator must remain finite.");
                }
                values[index] = total;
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
