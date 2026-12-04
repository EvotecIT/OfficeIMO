using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Evaluates a currency total once per change of a detail key in prepared report order.</summary>
internal sealed class ReportRunningSum(string name, string dataset, string valueField, string changeField) : ReportExpression(name) {
    internal override object Evaluate(ReportScope scope, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (scope.Rows.Count != 1) {
            throw new ReportException("REPORT_RUNNING_SUM_SCOPE", Source, "A running sum requires a single detail record.");
        }
        var values = scope.RunningValues(this, () => EvaluateRecords(scope, cancellationToken));
        if (!values.TryGetValue(scope.Rows[0], out decimal total)) {
            throw new ReportException("REPORT_RUNNING_SUM_SCOPE", Source, "The detail record does not belong to the running sum dataset.");
        }
        return total;
    }

    private IReadOnlyDictionary<DataRow, decimal> EvaluateRecords(ReportScope scope, CancellationToken token) {
        var rows = scope.Dataset(dataset);
        scope.SpendWork(rows.Count);
        var values = new Dictionary<DataRow, decimal>();
        decimal total = 0;
        int? previous = null;
        foreach (var row in rows) {
            token.ThrowIfCancellationRequested();
            if (ReportScope.Field(row, changeField) is not int key) {
                throw new ReportException("REPORT_RUNNING_SUM_VALUE", changeField, "A running sum requires a non-null integer change key.");
            }
            if (previous != key) {
                if (ReportScope.Field(row, valueField) is not decimal value) {
                    throw new ReportException("REPORT_RUNNING_SUM_VALUE", valueField, "A running sum requires a non-null currency value when its key changes.");
                }
                try {
                    total += value;
                } catch (OverflowException exception) {
                    throw new ReportException("REPORT_RUNNING_SUM_RANGE", Source, "The running sum exceeds the decimal range.", exception);
                }
                previous = key;
            }
            values.Add(row, total);
        }
        return values;
    }
}
