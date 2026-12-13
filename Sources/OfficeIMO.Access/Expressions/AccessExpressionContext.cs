using System.Globalization;

namespace OfficeIMO.Access {
    /// <summary>Explicit inputs for one Access expression evaluation. No host state or databases are consulted.</summary>
    public sealed class AccessExpressionContext {
        private readonly Dictionary<string, object?> _values = new(StringComparer.OrdinalIgnoreCase);
        internal IReadOnlyDictionary<string, object?> Fields => new System.Collections.ObjectModel.ReadOnlyDictionary<string, object?>(_values);
        internal const int MaximumText = 65535;

        /// <summary>Captures a Gregorian local wall clock, display culture, optional row and named parameters.</summary>
        public AccessExpressionContext(CultureInfo culture, DateTime asOf,
            IReadOnlyDictionary<string, object?>? fields = null, IReadOnlyDictionary<string, object?>? parameters = null,
            AccessAggregateScope? scope = null) {
            if (culture == null) throw new ArgumentNullException(nameof(culture));
            if (asOf.Kind != DateTimeKind.Unspecified) throw new ArgumentException("Supply an unspecified local wall clock.", nameof(asOf));
            Culture = CultureInfo.ReadOnly((CultureInfo)culture.Clone());
            AsOf = asOf;
            Scope = scope;
            Capture(fields, nameof(fields));
            Capture(parameters, nameof(parameters), isParameter: true);
        }

        internal AccessExpressionContext(AccessExpressionContext inputs, IReadOnlyDictionary<string, object?>? fields,
            AccessAggregateScope? scope = null) {
            Culture = inputs.Culture;
            AsOf = inputs.AsOf;
            Scope = scope;
            Capture(fields, nameof(fields));
        }

        internal AccessExpressionContext(AccessExpressionContext row, AccessAggregateScope totals) {
            Culture = row.Culture;
            AsOf = row.AsOf;
            Scope = totals;
            _values = row._values;
        }

        /// <summary>Read-only display culture used for numeric text.</summary>
        public CultureInfo Culture { get; }
        /// <summary>Explicit wall clock for Date() and Now().</summary>
        public DateTime AsOf { get; }

        /// <summary>Explicit dataset or group for aggregate functions. A missing scope is distinct from an empty one.</summary>
        public AccessAggregateScope? Scope { get; }

        private void Capture(IReadOnlyDictionary<string, object?>? values, string argument, bool isParameter = false) {
            if (values == null) return;
            foreach (var pair in values) {
                if (_values.Count == 510) throw new ArgumentException("Supply at most 510 fields and parameters combined.", argument);
                AccessNamedObject.ValidateName(pair.Key);
                if (_values.ContainsKey(pair.Key) || (isParameter && Scope?.Contains(pair.Key) == true)) throw new ArgumentException("Field and parameter names must be distinct.", argument);
                _values.Add(pair.Key, pair.Value switch {
                    null or DBNull => null,
                    byte number => (int)number,
                    short number => (int)number,
                    int or bool => pair.Value,
                    float single => AccessExpression.FiniteSingle(single),
                    double number => AccessExpression.Finite(number),
                    decimal amount => AccessCurrency.Require(amount),
                    string text when text.Length <= MaximumText => text,
                    DateTime date when date.Kind == DateTimeKind.Unspecified => date,
                    _ => throw new NotSupportedException("Supply null, Boolean, byte, Int16, Int32, Single, Double, Currency (Decimal), bounded text or an unspecified DateTime.")
                });
            }
        }

        internal void ValidateRow(IReadOnlyDictionary<string, AccessDataType> fields, int count, string argument) {
            foreach (var field in fields) {
                var value = Resolve(field.Key);
                if (field.Value == AccessDataType.Boolean) {
                    if (value is not bool) throw new ArgumentException($"Supply true or false for [{field.Key}] at row {count}.", argument);
                    continue;
                }
                if (value != null && !(field.Value switch {
                    AccessDataType.ShortText => value is string,
                    AccessDataType.DateTime => value is DateTime,
                    AccessDataType.Byte => value is int b && b >= byte.MinValue && b <= byte.MaxValue,
                    AccessDataType.Int16 => value is int n && n >= short.MinValue && n <= short.MaxValue,
                    AccessDataType.Int32 or AccessDataType.AutoNumber => value is int,
                    AccessDataType.Single => value is float,
                    AccessDataType.Double => value is double,
                    AccessDataType.Currency => value is decimal,
                    _ => false
                }))
                    throw new ArgumentException($"Incompatible value for [{field.Key}] at row {count}.", argument);
            }
        }

        internal object? Resolve(string name) => _values.TryGetValue(name, out var value) ? value :
            throw new KeyNotFoundException($"No field or parameter was supplied for [{name}].");
    }
}
