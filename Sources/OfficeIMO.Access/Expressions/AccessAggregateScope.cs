namespace OfficeIMO.Access {
    /// <summary>Immutable summaries of one explicitly supplied report or group, computed in a single pass.</summary>
    public sealed class AccessAggregateScope {
        private readonly Dictionary<string, Summary> _summaries = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>Summarizes the named fields without retaining the rows. Pass an empty sequence for a known empty scope.</summary>
        public AccessAggregateScope(IEnumerable<string> fields, IEnumerable<IReadOnlyDictionary<string, object?>> rows,
            CancellationToken cancellationToken = default) {
            if (fields == null) throw new ArgumentNullException(nameof(fields));
            if (rows == null) throw new ArgumentNullException(nameof(rows));
            cancellationToken.ThrowIfCancellationRequested();
            foreach (string field in fields) {
                cancellationToken.ThrowIfCancellationRequested();
                if (_summaries.Count == 255) throw new ArgumentException("Supply at most 255 aggregate fields.", nameof(fields));
                _summaries.Add(AccessNamedObject.ValidateName(field), new Summary());
            }

            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var row in rows) {
                cancellationToken.ThrowIfCancellationRequested();
                if (row == null) throw new ArgumentException("A scope cannot contain a missing row.", nameof(rows));
                seen.Clear();
                foreach (var pair in row) {
                    if (seen.Count == 255 || !seen.Add(pair.Key))
                        throw new ArgumentException("Supply at most 255 unambiguous fields per row.", nameof(rows));
                    if (_summaries.TryGetValue(pair.Key, out var summary)) summary.Add(pair.Value);
                }
                foreach (var field in _summaries.Keys)
                    if (!seen.Contains(field)) throw new KeyNotFoundException($"The supplied row is missing [{field}].");
                CountRow();
            }
        }

        private void CountRow() {
            if (RowCount == 1000000) throw new InvalidOperationException("An aggregate scope cannot exceed one million rows.");
            RowCount++;
        }

        // Transfer ownership at the group boundary. A completed scope never changes.
        internal sealed class Group {
            private readonly string[] _fields;
            private AccessAggregateScope _current;
            internal Group(string[] fields) {
                _fields = fields;
                _current = Start();
            }

            private AccessAggregateScope Start() => new(_fields, Array.Empty<IReadOnlyDictionary<string, object?>>());

            internal void Add(AccessExpressionContext row) {
                _current.CountRow();
                foreach (var pair in _current._summaries) pair.Value.Add(row.Resolve(pair.Key));
            }

            internal AccessAggregateScope Finish() {
                var completed = _current;
                _current = Start();
                return completed;
            }
        }

        /// <summary>Number of supplied rows, including rows where every value is null.</summary>
        public int RowCount { get; private set; }

        internal bool Contains(string name) => _summaries.ContainsKey(name);

        internal object? Evaluate(string function, string? field) {
            if (field == null) return RowCount;
            if (!_summaries.TryGetValue(field, out var summary))
                throw new KeyNotFoundException($"The supplied scope has no aggregate field [{field}].");
            if (function == "COUNT") return summary.Count;
            if (summary.Count == 0) return null;
            if (!summary.Numeric) throw new NotSupportedException("Sum, Avg, Min and Max require integer fields.");
            return function switch {
                "SUM" => (double)summary.Total,
                "AVG" => (double)summary.Total / summary.Count,
                "MIN" => (object)summary.Minimum,
                "MAX" => summary.Maximum,
                _ => throw new NotSupportedException()
            };
        }

        private sealed class Summary {
            internal int Count;
            internal bool Numeric = true;
            internal long Total;
            internal int Minimum = int.MaxValue;
            internal int Maximum = int.MinValue;

            internal void Add(object? value) {
                if (value is null or DBNull) return;
                Count++;
                if (value is not (int or byte or short)) {
                    Numeric = false;
                    return;
                }
                int number = value is int n ? n : value is byte b ? b : (short)value;
                Total += number;
                Minimum = Math.Min(Minimum, number);
                Maximum = Math.Max(Maximum, number);
            }
        }
    }
}
