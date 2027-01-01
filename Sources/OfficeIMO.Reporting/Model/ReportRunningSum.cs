using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Builds running expressions over the selected detail records in prepared report order.</summary>
internal static class ReportRunningSum {
    internal static ReportExpression OnIntegerChange(string name, string dataset, string valueField, string changeField) =>
        new OrderedSum<decimal>(name, dataset, 0m, (_, _) => {
            int? previous = null;
            return (row, total) => {
                if (!KeyChanged(row, changeField, ref previous)) return total;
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
                return next;
            };
        });

    internal static ReportExpression ForNumber(string name, string dataset, ReportSummaryOperation operation,
        string field, ReportExpression? calculation, string? changeField) =>
        new OrderedSum<double?>(name, dataset, operation is ReportSummaryOperation.Count or ReportSummaryOperation.DistinctCount ? 0 : null,
            (scope, token) => {
                var numbers = new ReportRecordAggregates.NumberSummary();
                HashSet<int>? identifiers = operation == ReportSummaryOperation.DistinctCount ? new() : null;
                int? previous = null;
                return (row, total) => {
                    if (changeField is not null && !KeyChanged(row, changeField, ref previous)) return total;
                    object? value = calculation is null ? ReportScope.Field(row, field)
                        : calculation.Evaluate(scope.WithRecord(row), token);
                    if (value is null) return total;
                    if (identifiers is not null) {
                        if (value is not int identifier) {
                            throw new ReportException("REPORT_RUNNING_SUM_VALUE", name, "A running distinct count requires an Int32 field.");
                        }
                        identifiers.Add(identifier);
                        return identifiers.Count;
                    }
                    if (value is not double number || double.IsInfinity(number) || double.IsNaN(number)) {
                        throw new ReportException("REPORT_RUNNING_SUM_VALUE", name, "A running total requires finite Number values.");
                    }

                    double next;
                    if (operation == ReportSummaryOperation.Sum) next = total.GetValueOrDefault() + number;
                    else if (operation == ReportSummaryOperation.Count) next = total.GetValueOrDefault() + 1;
                    else {
                        numbers.Add(number, operation);
                        if (operation == ReportSummaryOperation.SampleStandardDeviation && numbers.Count == 1) return null;
                        next = numbers.Value(operation);
                    }
                    if (double.IsInfinity(next) || double.IsNaN(next)) {
                        throw new ReportException("REPORT_RUNNING_SUM_RANGE", name, "The running total must remain finite.");
                    }
                    return next;
                };
            });

    private static bool KeyChanged(DataRow row, string changeField, ref int? previous) {
        if (ReportScope.Field(row, changeField) is not int key) {
            throw new ReportException("REPORT_RUNNING_SUM_VALUE", changeField, "A running total requires a non-null integer change key.");
        }
        if (previous == key) return false;
        previous = key;
        return true;
    }

    // A group header sees the first member and a footer the last. Keep the
    // original expression as the cache key for every detail and group placement.
    internal sealed class GroupValue(ReportExpression value, bool header) : ReportExpression(value.Source) {
        internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (scope.Rows.Count == 0) return null;
            var row = scope.Rows[header ? 0 : scope.Rows.Count - 1];
            return value.Evaluate(scope.WithRecord(row), cancellationToken);
        }
    }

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
