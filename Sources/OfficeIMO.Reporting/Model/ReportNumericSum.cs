using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Accumulates exact and floating-point report summaries without converting between their numeric profiles.</summary>
internal struct ReportNumericSum {
    internal static bool IsCurrency(decimal amount) =>
        amount is >= -922337203685477.5808m and <= 922337203685477.5807m && decimal.Round(amount, 4) == amount;

    private decimal _exact;
    private double _floating;

    internal static ReportExpression ForDataset(string name, string dataset, ReportExpression input) =>
        new DatasetSum(name, dataset, input);

    internal static ReportExpressionDefinition? DescribeDatasetSum(string dataset, ReportExpression input) =>
        input.Definition is { } operand ? new ReportExpressionDefinition.CalculatedSum(dataset, operand) : null;

    internal static double? CalculatedNumber(IReadOnlyList<DataRow> rows, ReportExpression input, ReportScope scope,
        string name, CancellationToken token) => SumNumbers(rows, row => input.Evaluate(scope.WithRecord(row), token), scope, name, token);

    internal static decimal CalculatedCurrency(IReadOnlyList<DataRow> rows, ReportExpression input, ReportScope scope,
        string name, CancellationToken token) {
        scope.SpendWork(rows.Count + 1L);
        return SumCurrency(rows, row => input.Evaluate(scope.WithRecord(row), token), name, false, token);
    }

    internal static decimal FieldCurrency(IEnumerable<DataRow> rows, string field, CancellationToken token) =>
        SumCurrency(rows, row => ReportScope.Field(row, field), field, true, token);

    private static decimal SumCurrency(IEnumerable<DataRow> rows, Func<DataRow, object?> read, string name, bool skipNull,
        CancellationToken token) {
        decimal sum = 0m;
        foreach (var row in rows) {
            token.ThrowIfCancellationRequested();
            object? value = read(row);
            if (value is null && skipNull) continue;
            if (value is not decimal amount) {
                throw new ReportException("REPORT_SUM_TYPE", name, "The Currency summary requires a decimal amount.");
            }
            if (!IsCurrency(amount)) {
                throw new ReportException("REPORT_SUM_RANGE", name, "The amount exceeds the four-place Currency range.");
            }
            sum += amount;
            if (!IsCurrency(sum)) {
                throw new ReportException("REPORT_SUM_RANGE", name, "The summary exceeds the four-place Currency range.");
            }
        }
        return sum;
    }

    internal static double? FieldNumber(IReadOnlyList<DataRow> rows, string field, ReportScope scope, CancellationToken token) =>
        SumNumbers(rows, row => ReportScope.Field(row, field), scope, field, token);

    private static double? SumNumbers(IReadOnlyList<DataRow> rows, Func<DataRow, object?> read, ReportScope scope,
        string name, CancellationToken token) {
        scope.SpendWork(rows.Count + 1L);
        var sum = new ReportNumericSum();
        bool hasValue = false;
        foreach (var row in rows) {
            token.ThrowIfCancellationRequested();
            object? value = read(row);
            if (value is null) continue;
            if (value is not double number) {
                throw new ReportException("REPORT_SUM_TYPE", name, "The summary formula must return a Number.");
            }
            sum.Add(number, name);
            hasValue = true;
        }
        return hasValue ? (double)sum.Value(floating: true, name) : null;
    }

    internal void Add(object? value, string field) {
        try {
            switch (value) {
                case int integer: _exact += integer; break;
                // Every integer type the dataset accepts fits a decimal exactly.
                case long or uint or ulong or short or ushort or byte or sbyte:
                    _exact += Convert.ToDecimal(value, System.Globalization.CultureInfo.InvariantCulture); break;
                case decimal currency: _exact += currency; break;
                case double number: _floating += number; break;
                case null: break;
                default: throw new ReportException("REPORT_SUM_TYPE", field, "The summary requires a numeric field.");
            }
        } catch (OverflowException exception) {
            throw new ReportException("REPORT_SUM_RANGE", field, "The report summary exceeds the supported decimal range.", exception);
        }
    }

    internal object Value(bool floating, string field) {
        if (double.IsInfinity(_floating) || double.IsNaN(_floating)) {
            throw new ReportException("REPORT_SUM_RANGE", field, "The report summary requires a finite total.");
        }
        return floating ? (object)_floating : _exact;
    }

    private sealed class DatasetSum(string name, string dataset, ReportExpression input) : ReportExpression(name) {
        internal override ReportExpressionDefinition? Definition => DescribeDatasetSum(dataset, input);

        internal override object? Evaluate(ReportScope scope, CancellationToken token) {
            token.ThrowIfCancellationRequested();
            var rows = scope.SelectedDatasetRows(dataset);
            return scope.CachedAggregate(this, rows, () => CalculatedNumber(rows, input, scope, Source, token));
        }
    }
}
