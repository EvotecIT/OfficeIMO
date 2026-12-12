using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Builds running expressions over the selected detail records in prepared report order.</summary>
internal static class ReportRunningSum {
    internal static ReportExpression OnIntegerChange(string name, string dataset, string valueField, string changeField) =>
        new OrderedSum<decimal>(name, dataset, 0m, (_, _) => {
            int? previous = null;
            return (row, total) => {
                if (ReportScope.Field(row, changeField) is not int key) {
                    throw new ReportException("REPORT_RUNNING_SUM_VALUE", changeField, "A running sum requires a non-null integer change key.");
                }
                if (previous == key) return total;
                if (ReportScope.Field(row, valueField) is not decimal value) {
                    throw new ReportException("REPORT_RUNNING_SUM_VALUE", valueField, "A running sum requires a non-null currency value when its key changes.");
                }
                // Validate the contribution before adding it. A later offset must not
                // hide an invalid amount or an out-of-range intermediate total.
                if (!ReportNumericSum.IsCurrency(value)) {
                    throw new ReportException("REPORT_RUNNING_SUM_RANGE", name, "The amount exceeds the four-place Currency range.");
                }
                decimal next = total + value;
                if (!ReportNumericSum.IsCurrency(next)) {
                    throw new ReportException("REPORT_RUNNING_SUM_RANGE", name, "The running sum exceeds the four-place Currency range.");
                }
                previous = key;
                return next;
            };
        });

    internal static ReportExpression ForEachNumber(string name, string dataset, ReportExpression operand) =>
        new OrderedSum<double?>(name, dataset, null, (scope, token) => (row, total) => {
            object? value = operand.Evaluate(scope.Child(null, [row]), token);
            if (value is null) return total;
            if (value is not double number) {
                throw new ReportException("REPORT_RUNNING_SUM_VALUE", name, "The running sum expression must return a Number.");
            }
            double next = total.GetValueOrDefault() + number;
            if (double.IsInfinity(next) || double.IsNaN(next)) {
                throw new ReportException("REPORT_RUNNING_SUM_RANGE", name, "The running sum must remain finite.");
            }
            return next;
        });

    internal static ReportExpression MaximumNumber(string name, string dataset, string field) =>
        new OrderedSum<double?>(name, dataset, null, (_, _) => (row, maximum) => {
            var value = ReportScope.Field(row, field);
            if (value is null) return maximum;
            if (value is not double number || double.IsInfinity(number) || double.IsNaN(number)) {
                throw new ReportException("REPORT_RUNNING_SUM_VALUE", name, "The running maximum requires finite Number values.");
            }
            return maximum is double previous ? Math.Max(number, previous) : number;
        });

    private sealed class OrderedSum<T>(string name, string dataset, T initialValue,
        Func<ReportScope, CancellationToken, Func<DataRow, T, T>> createStep) : ReportExpression(name) {
        internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (scope.Rows.Count == 0 && (scope.IsPageFooter || scope.Dataset(dataset).Count == 0)) return null;
            if (scope.Rows.Count != 1) {
                throw new ReportException("REPORT_RUNNING_SUM_SCOPE", Source, "A running sum requires a single detail record.");
            }
            var values = scope.RunningValues(this, () => EvaluateRecords(scope, cancellationToken));
            if (!values.TryGetValue(scope.Rows[0], out T? total)) {
                throw new ReportException("REPORT_RUNNING_SUM_SCOPE", Source, "The detail record does not belong to the running sum dataset.");
            }
            return total;
        }

        private IReadOnlyDictionary<DataRow, T> EvaluateRecords(ReportScope scope, CancellationToken token) {
            var rows = scope.Dataset(dataset);
            scope.SpendWork(rows.Count);
            var values = new Dictionary<DataRow, T>();
            var step = createStep(scope, token);
            T total = initialValue;
            foreach (var row in rows) {
                token.ThrowIfCancellationRequested();
                total = step(row, total);
                values.Add(row, total);
            }
            return values;
        }
    }
}
