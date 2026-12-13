using System.Globalization;

namespace OfficeIMO.Access {
    /// <summary>Immutable summaries of one explicitly supplied report or group, computed in a single pass.</summary>
    public sealed class AccessAggregateScope {
        private readonly Dictionary<string, Summary> _summaries = new(StringComparer.OrdinalIgnoreCase);

        private readonly Dictionary<string, Summary> _calculations = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>Summarizes the supplied expressions in one pass using invariant text casing.</summary>
        public static AccessAggregateScope ForExpressions(IEnumerable<AccessExpression> expressions,
            IEnumerable<IReadOnlyDictionary<string, object?>> rows, CancellationToken cancellationToken = default) =>
            ForExpressions(expressions, rows, CultureInfo.InvariantCulture, cancellationToken);

        /// <summary>Summarizes the supplied expressions in one pass. UCase and LCase use the supplied culture while reading rows.</summary>
        public static AccessAggregateScope ForExpressions(IEnumerable<AccessExpression> expressions,
            IEnumerable<IReadOnlyDictionary<string, object?>> rows, CultureInfo culture, CancellationToken cancellationToken = default) {
            if (expressions == null) throw new ArgumentNullException(nameof(expressions));
            if (rows == null) throw new ArgumentNullException(nameof(rows));
            cancellationToken.ThrowIfCancellationRequested();
            var inputs = new AccessExpressionContext(culture, DateTime.MinValue);
            var group = new Group(expressions, cancellationToken);
            foreach (var row in rows) {
                cancellationToken.ThrowIfCancellationRequested();
                if (row == null) throw new ArgumentException("A scope cannot contain a missing row.", nameof(rows));
                group.Add(new AccessExpressionContext(inputs, row));
            }
            cancellationToken.ThrowIfCancellationRequested();
            return group.Finish();
        }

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
            private readonly HashSet<string> _ordered = new(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<string, AccessExpression.EvaluateNode> _calculations = new(StringComparer.OrdinalIgnoreCase);

            internal Group(IEnumerable<AccessExpression> expressions, CancellationToken cancellation) {
                var fields = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                int count = 0;
                foreach (var expression in expressions) {
                    cancellation.ThrowIfCancellationRequested();
                    if (expression == null || ++count > 754)
                        throw new ArgumentException("Supply at most 754 non-null expressions.", nameof(expressions));
                    fields.UnionWith(expression.AggregateFields);
                    _ordered.UnionWith(expression.OrderedFields);
                    foreach (var item in expression.Calculations) _calculations[item.Key] = item.Value;
                    if (fields.Count > 255 || _calculations.Count > 255)
                        throw new ArgumentException("Supply at most 255 fields and 255 calculated arguments.", nameof(expressions));
                }
                _fields = fields.ToArray();
                _current = Start();
            }

            private AccessAggregateScope Start() {
                var scope = new AccessAggregateScope(_fields, Array.Empty<IReadOnlyDictionary<string, object?>>());
                foreach (var field in scope._summaries) field.Value.TrackText = _ordered.Contains(field.Key);
                foreach (string key in _calculations.Keys) scope._calculations.Add(key, new Summary());
                return scope;
            }

            internal void Add(AccessExpressionContext row) {
                _current.CountRow();
                foreach (var pair in _current._summaries) pair.Value.Add(row.Resolve(pair.Key));
                foreach (var pair in _calculations) _current._calculations[pair.Key].Add(pair.Value(row));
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

        internal object? Evaluate(string function, string? field, bool calculated) {
            if (field == null) return RowCount;
            var summaries = calculated ? _calculations : _summaries;
            if (!summaries.TryGetValue(field, out var summary))
                throw new KeyNotFoundException($"The supplied scope has no aggregate field [{field}].");
            if (function == "COUNT") return summary.Count;
            if (function is "FIRST" or "LAST") {
                var endpoint = summary.Endpoint(function == "FIRST");
                return calculated && endpoint is float single ? (double)single : endpoint;
            }
            if (summary.Count == 0) return null;
            if (summary.TextCount == summary.Count && function is "MIN" or "MAX")
                return function == "MIN" ? summary.TextMinimum : summary.TextMaximum;
            if (summary.DateCount == summary.Count) return function switch {
                "MIN" => summary.Earliest,
                "MAX" => summary.Latest,
                _ => throw new NotSupportedException("Date/Time fields support Count, Min and Max.")
            };
            if (!summary.Numeric) throw new NotSupportedException("Use numeric values for Sum, Avg, variance and standard deviation, and numeric, Date/Time or supported General Legacy Short Text values for Min and Max.");
            if ((summary.DoubleCount != 0 && summary.DoubleCount != summary.Count) ||
                (summary.SingleCount != 0 && summary.SingleCount != summary.Count))
                throw new NotSupportedException("Supply consistent Single or Double values for a floating-point aggregate.");
            if (function is "VAR" or "VARP" or "STDEV" or "STDEVP") {
                bool sample = function is "VAR" or "STDEV";
                // DAO squares a Single before widening it. Even one observation
                // can leave a small residual against the square of the Double sum.
                if (summary.Count == 1 && (sample || summary.SingleCount == 0)) return sample ? null : 0d;
                double variance = summary.Variance(sample);
                return function is "STDEV" or "STDEVP" ? Math.Sqrt(variance) : variance;
            }
            if (summary.DoubleCount != 0) {
                if (!calculated && summary.SingleCount != 0) {
                    if (function == "MIN") return (float)summary.DoubleMinimum;
                    if (function == "MAX") return (float)summary.DoubleMaximum;
                }
                return function switch {
                    "SUM" => AccessExpression.Finite(summary.DoubleTotal),
                    "AVG" => AccessExpression.Finite(summary.DoubleTotal / summary.Count),
                    "MIN" => summary.DoubleMinimum,
                    "MAX" => summary.DoubleMaximum,
                    _ => throw new NotSupportedException()
                };
            }
            if (summary.Currency) return function switch {
                "SUM" => AccessCurrency.Require(summary.Total),
                "AVG" => AccessCurrency.Average(summary.Total, summary.Count),
                "MIN" => summary.Minimum,
                "MAX" => summary.Maximum,
                _ => throw new NotSupportedException()
            };
            // Decimal can retain a negative sign after cancelling integer terms.
            // DAO returns positive zero for both the sum and the average.
            double integerTotal = summary.Total == 0 ? 0d : (double)summary.Total;
            return function switch {
                "SUM" => integerTotal,
                "AVG" => integerTotal / summary.Count,
                "MIN" => (object)(int)summary.Minimum,
                "MAX" => (int)summary.Maximum,
                _ => throw new NotSupportedException()
            };
        }

        private sealed class Summary {
            internal int Count;
            internal bool Numeric = true;
            internal int DateCount;
            internal DateTime Earliest = DateTime.MaxValue;
            internal DateTime Latest = DateTime.MinValue;
            internal bool Currency;
            internal int SingleCount;
            internal int DoubleCount;
            internal double DoubleTotal;
            internal double DoubleMinimum = double.MaxValue;
            internal double DoubleMaximum = double.MinValue;
            internal decimal Total;
            internal decimal Minimum = decimal.MaxValue;
            internal decimal Maximum = decimal.MinValue;

            private double _squares;
            private decimal _currencySquares;
            private bool _currencyOverflow;

            // Match DAO's raw moments, including cancellation for large, close inputs.
            // Delay range checks so a failed square never invalidates unrelated aggregates.
            internal double Variance(bool sample) {
                double numerator;
                if (Currency) {
                    if (_currencyOverflow) throw new OverflowException("Currency square exceeds the supported range.");
                    decimal total = AccessCurrency.Require(Total);
                    decimal square = AccessCurrency.Require(decimal.Round(total * total, 4));
                    numerator = (double)(AccessCurrency.Require(_currencySquares * Count) - square);
                } else {
                    double total = DoubleCount == 0 ? (double)Total : DoubleTotal;
                    numerator = Count * _squares - total * total;
                }
                double denominator = (double)Count * (sample ? Count - 1 : Count);
                return AccessExpression.Finite(Math.Abs(numerator) / denominator);
            }

            private static readonly object Unsupported = new();
            internal bool TrackText = true;
            internal int TextCount;
            internal string? TextMinimum, TextMaximum;
            private byte[]? _minimumKey, _maximumKey;
            private bool _hasRow;
            private object? _first;
            private object? _last;

            internal object? Endpoint(bool first) {
                var value = first ? _first : _last;
                if (ReferenceEquals(value, Unsupported))
                    throw new NotSupportedException("First and Last require supported scalar values.");
                return value;
            }

            internal void Add(object? value) {
                // Capture before skipping nulls. Never retain arbitrary objects supplied for Count.
                _last = value switch {
                    null or DBNull or "" => null,
                    byte b => (int)b,
                    short n => (int)n,
                    bool flag => flag ? -1 : 0,
                    int or float or double or decimal => value,
                    string text when text.Length <= AccessExpressionContext.MaximumText => text,
                    DateTime date when date.Kind == DateTimeKind.Unspecified => date,
                    _ => Unsupported
                };
                if (!_hasRow) {
                    _first = _last;
                    _hasRow = true;
                }
                if (value is null or DBNull) return;
                Count++;
                if (value is double or float) {
                    double real;
                    if (value is float single) {
                        real = AccessExpression.FiniteSingle(single);
                        SingleCount++;
                        _squares += (float)(single * single);
                    } else {
                        real = AccessExpression.Finite((double)value);
                        _squares += real * real;
                    }
                    DoubleCount++;
                    // Sum can overflow without invalidating Count, Min or Max.
                    DoubleTotal += real;
                    DoubleMinimum = Math.Min(DoubleMinimum, real);
                    DoubleMaximum = Math.Max(DoubleMaximum, real);
                    return;
                }
                value = AccessExpression.NumericOperand(value);
                if (value is not (int or byte or short or decimal)) {
                    Numeric = false;
                    if (TrackText && value is string textValue && AccessNativeWriter.SupportsReportText(textValue)) {
                        // DAO counts empty text but excludes it from both extrema.
                        TextCount++;
                        if (textValue.Length == 0) return;
                        var key = AccessNativeWriter.ReportTextKey(textValue);
                        if (_minimumKey == null || AccessNativeWriter.CompareBytes(key, _minimumKey) < 0) {
                            _minimumKey = key;
                            TextMinimum = textValue;
                        }
                        if (_maximumKey == null || AccessNativeWriter.CompareBytes(key, _maximumKey) > 0) {
                            _maximumKey = key;
                            TextMaximum = textValue;
                        }
                    }
                    if (value is DateTime date && date.Kind == DateTimeKind.Unspecified) {
                        DateCount++;
                        if (DateCount == 1 || AccessExpression.CompareDates(date, Earliest) < 0) Earliest = date;
                        if (DateCount == 1 || AccessExpression.CompareDates(date, Latest) > 0) Latest = date;
                    }
                    return;
                }
                decimal number = value switch {
                    decimal amount => AccessCurrency.Require(amount),
                    int n => n,
                    byte b => b,
                    _ => (short)value
                };
                Currency |= value is decimal;
                Total += number;
                double operand = (double)number;
                _squares += operand * operand;
                // Currency products round individually. Limit before multiplication
                // to avoid overflowing decimal while collecting a plain Count or Min.
                if (Math.Abs(number) > 30370005m) _currencyOverflow = true;
                else _currencySquares += decimal.Round(number * number, 4);
                Minimum = Math.Min(Minimum, number);
                Maximum = Math.Max(Maximum, number);
            }
        }
    }
}
