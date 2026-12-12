using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Evaluates typed record summaries whose results cannot be derived from a sum alone.</summary>
internal static class ReportRecordAggregates {
    internal static object Evaluate(ReportRecordSummary summary, IReadOnlyList<DataRow> rows, ReportScope scope, CancellationToken token) {
        scope.SpendWork(rows.Count + 1L);
        if (summary.CurrencyAggregate) return Currency(summary, rows, token);
        return summary.Operation switch {
            ReportSummaryOperation.Count or ReportSummaryOperation.DistinctCount => Count(summary, rows, token),
            _ => Numeric(summary, rows, scope, token)
        };
    }

    private static object Currency(ReportRecordSummary summary, IReadOnlyList<DataRow> rows, CancellationToken token) {
        int count = 0;
        decimal total = 0;
        foreach (var row in rows) {
            token.ThrowIfCancellationRequested();
            if (ReportScope.Field(row, summary.Field) is not { } value) continue;
            if (value is not decimal amount || amount is < -922337203685477.5808m or > 922337203685477.5807m
                || decimal.Round(amount, 4) != amount) {
                throw new ReportException("REPORT_SUMMARY_TYPE", summary.Field, "The summary requires four-place Currency amounts.");
            }
            total += amount;
            count++;
        }
        if (summary.Operation == ReportSummaryOperation.Count) return count;
        return count == 0 ? DBNull.Value : total / count;
    }

    private static int Count(ReportRecordSummary summary, IReadOnlyList<DataRow> rows, CancellationToken token) {
        HashSet<int>? distinct = summary.Operation == ReportSummaryOperation.DistinctCount ? new() : null;
        int count = 0;
        foreach (var row in rows) {
            token.ThrowIfCancellationRequested();
            if (ReportScope.Field(row, summary.Field) is not { } value) continue;
            if (distinct is null && value is string) {
                count++;
                continue;
            }
            if (distinct is null && value is double number) {
                RequireFinite(number, summary.Field);
                count++;
                continue;
            }
            if (value is not int identifier) {
                throw new ReportException("REPORT_SUMMARY_TYPE", summary.Field, distinct is null
                    ? "The count requires an Int32, Number or text field." : "The distinct count requires an Int32 field.");
            }
            if (distinct is null || distinct.Add(identifier)) count++;
        }
        return count;
    }

    private static object Numeric(ReportRecordSummary summary, IReadOnlyList<DataRow> rows, ReportScope scope, CancellationToken token) {
        var numbers = new NumberSummary();
        var calculation = summary.Calculation;
        foreach (var row in rows) {
            token.ThrowIfCancellationRequested();
            object? value = calculation is null ? ReportScope.Field(row, summary.Field) : calculation.Evaluate(scope.WithRecord(row), token);
            if (value is null) continue;
            if (value is not double number) {
                throw new ReportException("REPORT_SUMMARY_TYPE", summary.Field, "The summary requires a Number value.");
            }
            RequireFinite(number, summary.Field);
            numbers.Add(number, summary.Operation);
        }
        if (numbers.Count == 0 || (summary.Operation == ReportSummaryOperation.SampleStandardDeviation && numbers.Count == 1)) {
            return DBNull.Value;
        }
        double result = numbers.Value(summary.Operation);
        RequireFinite(result, summary.Field);
        return result;
    }

    private static void RequireFinite(double value, string field) {
        if (double.IsInfinity(value) || double.IsNaN(value)) {
            throw new ReportException("REPORT_SUMMARY_RANGE", field, "The summary requires finite numbers and a finite result.");
        }
    }

    private struct NumberSummary {
        private double _value;
        private double _origin;
        private double _scale;
        private double _scaledSquares;
        private bool _quarterUnits;
        private double _sumDivisor;
        private double _sumCorrection;

        internal int Count { get; private set; }

        internal void Add(double number, ReportSummaryOperation operation) {
            if (++Count == 1) {
                _origin = number;
                _value = operation == ReportSummaryOperation.SampleStandardDeviation ? 0 : number;
                _sumDivisor = 1;
                return;
            }
            switch (operation) {
                case ReportSummaryOperation.Minimum: _value = Math.Min(_value, number); break;
                case ReportSummaryOperation.Maximum: _value = Math.Max(_value, number); break;
                case ReportSummaryOperation.Average:
                    AddToMean(number);
                    break;
                case ReportSummaryOperation.SampleStandardDeviation:
                    AddDeviation(number);
                    break;
            }
        }

        internal double Value(ReportSummaryOperation operation) => operation switch {
            ReportSummaryOperation.Average => FinishMean(),
            ReportSummaryOperation.SampleStandardDeviation =>
                _scale * (Math.Sqrt(_scaledSquares / (Count - 1)) * (_quarterUnits ? 4 : 1)),
            _ => _value
        };

        private void AddToMean(double number) {
            double term = number / _sumDivisor;
            double next = _value + term;
            if (double.IsInfinity(next)) {
                // Halving both operands leaves enough headroom without changing their binary significands.
                _sumDivisor *= 2;
                _value *= .5;
                _sumCorrection *= .5;
                term *= .5;
                next = _value + term;
            }
            // Compensate for the low-order bits lost when adding unequal magnitudes.
            _sumCorrection += Math.Abs(_value) >= Math.Abs(term) ? (_value - next) + term : (term - next) + _value;
            _value = next;
        }

        private double FinishMean() {
            double total = _value + _sumCorrection;
            double divisor = Count / _sumDivisor;
            return double.IsInfinity(total) ? _value / divisor + _sumCorrection / divisor : total / divisor;
        }

        private void AddDeviation(double number) {
            // Center the online variance to retain small differences between large, nearby values.
            // Scale each increment before squaring it to preserve the Number exponent range.
            if (!_quarterUnits && (Math.Abs(number) > double.MaxValue / 4 || Math.Abs(_origin) > double.MaxValue / 4)) {
                // Leave room for both subtractions when samples approach opposite ends of the Number range.
                _quarterUnits = true;
                _origin *= .25;
                _value *= .25;
                _scale *= .25;
            }
            if (_quarterUnits) number *= .25;
            double difference = (number - _origin) - _value;
            _value += difference / Count;
            double increment = Math.Abs(difference) * Math.Sqrt((Count - 1d) / Count);
            if (increment == 0) return;
            if (increment > _scale) {
                double ratio = _scale / increment;
                _scaledSquares = 1 + _scaledSquares * ratio * ratio;
                _scale = increment;
            } else {
                double ratio = increment / _scale;
                _scaledSquares += ratio * ratio;
            }
        }
    }
}
