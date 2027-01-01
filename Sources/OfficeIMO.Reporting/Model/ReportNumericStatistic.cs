using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Numeric formula summaries over the selected dataset, shared across placements in one execution.</summary>
internal sealed class ReportNumericStatistic(string name, string dataset, ReportSummaryOperation operation,
    ReportExpression value, ReportExpression? other = null, int rank = 0) : ReportExpression(name) {
    internal override object? Evaluate(ReportScope scope, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        var rows = scope.SelectedDatasetRows(dataset);
        return scope.CachedAggregate(this, rows, () => Compute(rows, scope, token));
    }

    private double? Compute(IReadOnlyList<DataRow> rows, ReportScope scope, CancellationToken token) {
        scope.SpendWork(rows.Count + 1L);
        var summary = new ReportRecordAggregates.NumberSummary();
        var paired = new PairSummary();
        var ordered = operation is ReportSummaryOperation.Median or ReportSummaryOperation.Percentile
            or ReportSummaryOperation.MostFrequent or ReportSummaryOperation.NthLargest or ReportSummaryOperation.NthSmallest
            or ReportSummaryOperation.DistinctCount ? new SortedDictionary<double, int>() : null;
        int count = 0;
        foreach (var row in rows) {
            token.ThrowIfCancellationRequested();
            var current = scope.WithRecord(row);
            if (value.Evaluate(current, token) is not { } first) continue;
            double number = Number(first);
            if (other is not null) {
                if (other.Evaluate(current, token) is not { } second) continue;
                if (!paired.Add(number, Number(second), operation))
                    throw new ReportException("REPORT_SUMMARY_RANGE", Source, "The calculation exceeds the summary's numeric range.");
            } else if (ordered is not null) {
                // Both time and auxiliary space are charged before growing the index.
                int comparisons = 1;
                for (int size = ordered.Count; size > 1; size >>= 1) comparisons++;
                scope.SpendWork(comparisons);
                ordered.TryGetValue(number, out int seen);
                ordered[number] = seen + 1;
            } else if (operation != ReportSummaryOperation.Count) {
                summary.Add(number, operation);
            }
            count++;
        }
        if (operation == ReportSummaryOperation.Count) return count;
        if (operation == ReportSummaryOperation.DistinctCount) return ordered!.Count;
        if (count == 0 || count == 1 && operation is ReportSummaryOperation.SampleStandardDeviation or ReportSummaryOperation.SampleVariance)
            return null;
        if (ordered is not null) return Ranked(ordered, count, scope, token);
        double? result = other is null ? summary.Value(operation) : paired.Result(operation);
        return result is double answer ? Number(answer) : null;
    }

    private double Number(object raw) {
        if (raw is not double number || double.IsNaN(number) || double.IsInfinity(number))
            throw new ReportException("REPORT_SUMMARY_RANGE", Source, "The summary needs finite Number values and a finite result.");
        return number;
    }

    private double Ranked(SortedDictionary<double, int> counts, int total, ReportScope scope, CancellationToken token) {
        scope.SpendWork(counts.Count);
        if (operation == ReportSummaryOperation.MostFrequent) {
            if (counts.Count == total) return counts.First().Key;
            // Keep at most N candidates. Equally frequent values rank from low to high.
            var candidates = new SortedSet<(int Frequency, double Value)>();
            foreach (var entry in counts) {
                token.ThrowIfCancellationRequested();
                scope.SpendWork(1);
                candidates.Add((-entry.Value, entry.Key));
                if (candidates.Count > rank) candidates.Remove(candidates.Max);
            }
            return candidates.Count == rank ? candidates.Max.Value : throw MissingRank();
        }
        double position = operation switch {
            ReportSummaryOperation.NthLargest => total - rank,
            ReportSummaryOperation.NthSmallest => rank - 1,
            ReportSummaryOperation.Median => (total - 1) / 2d,
            ReportSummaryOperation.Percentile => (total - 1d) * rank / 100,
            _ => throw new InvalidOperationException()
        };
        if (position < 0 || position >= total) throw MissingRank();
        int lower = (int)position;
        double fraction = position - lower;
        int seen = 0;
        double previous = 0;
        foreach (var entry in counts) {
            token.ThrowIfCancellationRequested();
            seen += entry.Value;
            if (lower >= seen) continue;
            if (seen - entry.Value > lower) return Number(previous * (1 - fraction) + entry.Key * fraction);
            if (fraction == 0 || lower + 1 < seen) return entry.Key;
            previous = entry.Key;
        }
        throw MissingRank();
    }

    private ReportException MissingRank() =>
        new("REPORT_SUMMARY_RANGE", Source, "The requested rank is outside the available summary values.");

    private struct PairSummary {
        private int _count;
        private double _meanX, _meanY, _xx, _yy, _xy, _weight;

        internal bool Add(double x, double y, ReportSummaryOperation operation) {
            _count++;
            if (operation == ReportSummaryOperation.WeightedAverage) {
                _xy += x * y;
                _weight += y;
                return Finite(_xy) && Finite(_weight);
            }
            double dx = x - _meanX, dy = y - _meanY;
            _meanX += dx / _count;
            _meanY += dy / _count;
            _xx += dx * (x - _meanX);
            _yy += dy * (y - _meanY);
            _xy += dx * (y - _meanY);
            return Finite(_xy) && (operation != ReportSummaryOperation.Correlation || Finite(_xx) && Finite(_yy));
        }

        private static bool Finite(double value) => !double.IsInfinity(value) && !double.IsNaN(value);

        internal double? Result(ReportSummaryOperation operation) => operation switch {
            ReportSummaryOperation.WeightedAverage => _weight == 0 ? null : _xy / _weight,
            ReportSummaryOperation.Covariance => _xy / _count,
            ReportSummaryOperation.Correlation => _xx == 0 || _yy == 0 ? null : _xy / Math.Sqrt(_xx) / Math.Sqrt(_yy),
            _ => throw new InvalidOperationException()
        };
    }
}
