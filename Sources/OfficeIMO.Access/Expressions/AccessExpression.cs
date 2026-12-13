using System.Globalization;

namespace OfficeIMO.Access {
    /// <summary>An immutable, explicitly evaluated Access control expression in the supported pure subset.</summary>
    public sealed partial class AccessExpression {
        internal delegate object? EvaluateNode(AccessExpressionContext context);
        private readonly EvaluateNode _root;

        internal IReadOnlyCollection<string> Fields { get; }
        internal IReadOnlyCollection<string> AggregateFields { get; }
        private readonly HashSet<string> _numericFields;
        private readonly HashSet<string> _orderedFields;
        private readonly HashSet<string> _textFields;
        private readonly HashSet<string> _dateFields;
        private readonly HashSet<string> _nonTextFields;
        internal bool HasAggregate { get; }
        internal IReadOnlyList<(string Left, string Right)> ComparedFields { get; }

        internal IEnumerable<string> OrderedFields => _orderedFields;

        internal bool AcceptsField(string name, AccessDataType type, bool supportsOrdering) =>
            (type == AccessDataType.DateTime || !_dateFields.Contains(name)) &&
            (type == AccessDataType.ShortText || !_textFields.Contains(name)) && type switch {
            AccessDataType.Byte or AccessDataType.Int16 or AccessDataType.Int32 or AccessDataType.AutoNumber
                or AccessDataType.Currency or AccessDataType.Single or AccessDataType.Double or AccessDataType.Boolean => true,
            AccessDataType.DateTime => !_numericFields.Contains(name),
            AccessDataType.ShortText => !_nonTextFields.Contains(name)
                && !_numericFields.Contains(name) && (supportsOrdering || !_orderedFields.Contains(name)),
            _ => false
        };
        internal IReadOnlyDictionary<string, EvaluateNode> Calculations { get; }

        private AccessExpression(string source, Parser parser) {
            Source = source;
            _root = parser.Parse();
            _textFields = parser.TextFields;
            _dateFields = parser.DateFields;
            _nonTextFields = parser.NonTextFields;
            Fields = parser.Fields;
            ComparedFields = parser.ComparedFields;
            _numericFields = parser.NumericFields;
            _orderedFields = parser.OrderedFields;
            AggregateFields = parser.AggregateFields;
            HasAggregate = parser.HasAggregate;
            Calculations = parser.Calculations;
        }

        /// <summary>Original expression text, including the leading equals sign.</summary>
        public string Source { get; }

        /// <summary>Parses an expression without reading fields or invoking any function.</summary>
        public static AccessExpression Parse(string source) {
            if (source == null) throw new ArgumentNullException(nameof(source));
            if (source.Length > 4096) throw new ArgumentException("An expression cannot exceed 4096 characters.", nameof(source));
            return new AccessExpression(source, new Parser(source));
        }

        /// <summary>Evaluates against explicit inputs. Access Null is returned as null. Unsupported coercions throw.</summary>
        public object? Evaluate(AccessExpressionContext context) =>
            _root(context ?? throw new ArgumentNullException(nameof(context)));

        // A Yes/No field remains Boolean in a condition. Only numeric operations
        // use Access's signed representation, where True is all bits set.
        internal static object NumericOperand(object value) => value switch {
            bool flag => flag ? -1 : 0,
            float single => (double)single,
            _ => value
        };

        private static bool? Compare(AccessComparison comparison, object? left, object? right, bool allowText) {
            if (left == null || right == null) return null;
            left = NumericOperand(left);
            right = NumericOperand(right);
            int order;
            if (allowText && left is string x && right is string y)
                order = AccessNativeWriter.CompareBytes(AccessNativeWriter.ReportTextKey(x), AccessNativeWriter.ReportTextKey(y));
            else if (left is DateTime first && right is DateTime second)
                order = CompareDates(RequireDate(first), RequireDate(second));
            else if (left is int or decimal && right is int or decimal)
                order = Amount(left).CompareTo(Amount(right));
            else if (left is int or double && right is int or double)
                order = (left is double a ? a : (int)left).CompareTo(right is double b ? b : (int)right);
            else throw new NotSupportedException("Compare two dates, compatible numeric values or General Legacy Short Text fields and literals.");
            return comparison switch {
                AccessComparison.Equal => order == 0,
                AccessComparison.NotEqual => order != 0,
                AccessComparison.LessThan => order < 0,
                AccessComparison.LessThanOrEqual => order <= 0,
                AccessComparison.GreaterThan => order > 0,
                AccessComparison.GreaterThanOrEqual => order >= 0,
                _ => throw new ArgumentOutOfRangeException(nameof(comparison))
            };
        }

        private static decimal Amount(object value) => value is decimal amount ? amount : (int)value;

        private static double QuotientOperand(object value) => value switch {
            int number => number,
            double real => real,
            decimal currency => (double)currency,
            _ => throw new NotSupportedException("Division requires numeric operands.")
        };

        // Integer division and Mod round each operand independently, including
        // the divisor. Keep Currency in decimal until after midpoint rounding.
        private static int IntegerOperand(object value) => value switch {
            int number => number,
            double real => checked((int)Math.Round(real, MidpointRounding.ToEven)),
            decimal currency => checked((int)decimal.Round(currency, 0, MidpointRounding.ToEven)),
            _ => throw new NotSupportedException("Integer division and Mod require numeric operands.")
        };

        private static object? Binary(char op, object? left, object? right, CultureInfo culture) {
            if (op == '&') {
                if (left == null && right == null) return null;
                string prefix = Text(left, culture);
                string suffix = Text(right, culture);
                if (prefix.Length + suffix.Length > AccessExpressionContext.MaximumText)
                    throw new InvalidOperationException("The concatenated text exceeds the expression limit.");
                return prefix + suffix;
            }
            if (left == null || right == null) return null;
            // Keep Single intermediates at their declared precision until a wider
            // operand enters the expression. DAO widens calculated output fields.
            if (left is float x32 && right is float y32 && op is '+' or '-' or '*' or '/')
                return FiniteSingle(op switch {
                    '+' => x32 + y32,
                    '-' => x32 - y32,
                    '*' => x32 * y32,
                    _ => y32 == 0 ? throw new DivideByZeroException() : x32 / y32
                });
            left = NumericOperand(left);
            right = NumericOperand(right);
            if (op == '/') {
                double dividend = QuotientOperand(left), divisor = QuotientOperand(right);
                if (divisor == 0) throw new DivideByZeroException();
                return Finite(dividend / divisor);
            }
            if (op is '\\' or '%') {
                int dividend = IntegerOperand(left), divisor = IntegerOperand(right);
                if (divisor == 0) throw new DivideByZeroException();
                return op == '\\' ? checked(dividend / divisor) : (int)((long)dividend % divisor);
            }
            if ((left is decimal || right is decimal) && left is int or decimal && right is int or decimal) {
                decimal first = Amount(left), second = Amount(right);
                return AccessCurrency.Require(op switch {
                    '+' => first + second,
                    '-' => first - second,
                    '*' => decimal.Round(first * second, 4, MidpointRounding.ToEven),
                    _ => throw new NotSupportedException()
                });
            }
            if ((left is double || right is double) && left is int or double && right is int or double) {
                double x = left is double l ? l : (int)left;
                double y = right is double r ? r : (int)right;
                return op switch {
                    '+' => Finite(x + y),
                    '-' => Finite(x - y),
                    '*' => Finite(x * y),
                    _ => throw new NotSupportedException()
                };
            }
            if (left is not int a || right is not int b)
                throw new NotSupportedException("Arithmetic requires numeric operands.");
            return op switch {
                '+' => checked(a + b),
                '-' => checked(a - b),
                '*' => checked(a * b),
                _ => throw new NotSupportedException()
            };
        }

        internal static float FiniteSingle(float value) => float.IsInfinity(value) || float.IsNaN(value)
            ? throw new OverflowException("A Single value or calculation exceeded the finite numeric range.") : value;

        internal static double Finite(double value) => double.IsInfinity(value) || double.IsNaN(value)
            ? throw new OverflowException("A Double value or calculation exceeded the finite numeric range.") : value;

        internal static string Text(object? value, CultureInfo culture) => value switch {
            null => "",
            string text => text,
            int number => number.ToString(culture),
            float single => single.ToString("G7", culture),
            double number => number.ToString("G15", culture),
            decimal amount => amount.ToString("0.####", culture),
            bool flag => flag ? "-1" : "0",
            _ => throw new NotSupportedException("Format dates explicitly before concatenating.")
        };

        private static object? NumericFunction(string function, object? operand) {
            if (operand == null) return null;
            var value = NumericOperand(operand);
            if (value is not (int or double or decimal))
                throw new NotSupportedException("Supply a number or Yes/No value.");
            // DAO promotes Abs to Double even for Currency. Fix and Int preserve Currency.
            if (function == "ABS") return Math.Abs(Convert.ToDouble(value, System.Globalization.CultureInfo.InvariantCulture));
            if (function == "SGN") return value is double d ? Math.Sign(d) : Math.Sign(Amount(value));
            if (value is int) return value;
            if (value is double number) return function == "FIX" ? Math.Truncate(number) : Math.Floor(number);
            return AccessCurrency.Require(function == "FIX" ? decimal.Truncate((decimal)value) : decimal.Floor((decimal)value));
        }

        private static EvaluateNode Function(string name, List<EvaluateNode> args) {
            string function = name.ToUpperInvariant();
            switch (function, args.Count) {
                case ("ABS" or "FIX" or "INT" or "SGN", 1): return c => NumericFunction(function, args[0](c));
                case ("DATE", 0): return c => c.AsOf.Date;
                case ("NOW", 0): return c => c.AsOf;
                case ("ISNULL", 1): return c => args[0](c) == null;
                case ("IIF", 3): return c => {
                    // Both arguments are evaluated, even if the condition is null.
                    var test = args[0](c);
                    var yes = args[1](c);
                    var no = args[2](c);
                    return test switch {
                        true => yes, false or null => no,
                        _ => throw new NotSupportedException("IIf requires a Boolean or Null condition.")
                    };
                };
                case ("FORMAT", 2): return c => FormatValue(args[0](c), args[1](c), c.Culture);
                case ("DATEVALUE", 1): return c => Unary(args[0](c), (DateTime date) => RequireDate(date).Date);
                case ("TIMEVALUE", 1): return c => Unary(args[0](c), (DateTime date) => AutomationEpoch + RequireDate(date).TimeOfDay);
                case ("DATESERIAL", 3): return c => DateSerial(args[0](c), args[1](c), args[2](c));
                case ("TIMESERIAL", 3): return c => TimeSerial(args[0](c), args[1](c), args[2](c));
                case ("DATEADD", 3): return c => DateAdd(args[0](c), args[1](c), args[2](c));
                case ("DATEDIFF", 3 or 4 or 5): return c => DateDiff(args[0](c), args[1](c), args[2](c),
                    args.Count >= 4 ? args[3](c) : 1, args.Count == 5 ? args[4](c) : 1);
                case ("DATEPART", 2 or 3 or 4): return c => DatePart(args[0](c), args[1](c),
                    args.Count >= 3 ? args[2](c) : 1, args.Count == 4 ? args[3](c) : 1);
                case ("WEEKDAY", 1 or 2): return c => Weekday(args[0](c), args.Count == 2 ? args[1](c) : 1);
                case ("HOUR", 1): return c => Unary(args[0](c), (DateTime date) => date.Hour);
                case ("MINUTE", 1): return c => Unary(args[0](c), (DateTime date) => date.Minute);
                case ("SECOND", 1): return c => Unary(args[0](c), (DateTime date) => date.Second);
                case ("LEFT" or "RIGHT", 2): return c => Slice(args[0](c), 1, args[1](c), name.Equals("Right", StringComparison.OrdinalIgnoreCase));
                case ("MID", 2 or 3): return c => Slice(args[0](c), args[1](c), args.Count == 3 ? args[2](c) : int.MaxValue, false);
                case ("LTRIM", 1): return c => Unary(args[0](c), (string text) => text.TrimStart(' '));
                case ("RTRIM", 1): return c => Unary(args[0](c), (string text) => text.TrimEnd(' '));
                case ("UCASE", 1): return c => Unary(args[0](c), (string text) => ChangeCase(text, c.Culture, true));
                case ("LCASE", 1): return c => Unary(args[0](c), (string text) => ChangeCase(text, c.Culture, false));
                case ("LEN", 1): return c => Unary(args[0](c), (string text) => text.Length);
                case ("TRIM", 1): return c => Unary(args[0](c), (string text) => text.Trim(' '));
                case ("YEAR", 1): return c => Unary(args[0](c), (DateTime date) => date.Year);
                case ("MONTH", 1): return c => Unary(args[0](c), (DateTime date) => date.Month);
                case ("DAY", 1): return c => Unary(args[0](c), (DateTime date) => date.Day);
                default: throw new NotSupportedException("Unsupported Access function or argument count.");
            }
        }

        private static string ChangeCase(string text, CultureInfo culture, bool upper) {
            var result = upper ? text.ToUpper(culture) : text.ToLower(culture);
            if (result.Length > AccessExpressionContext.MaximumText)
                throw new InvalidOperationException("The converted text exceeds the expression limit.");
            return result;
        }

        private static string? Slice(object? value, object? start, object? length, bool right) {
            if (value == null) return null;
            if (value is not string text || start is not int first || first < 1 || length is not int count || count < 0)
                throw new NotSupportedException("Supply text, a positive one-based start and a nonnegative integer length.");
            if (first > text.Length || count == 0) return string.Empty;
            int offset = right ? Math.Max(0, text.Length - count) : first - 1;
            count = Math.Min(count, text.Length - offset);
            if (char.IsLowSurrogate(text[offset]) || char.IsHighSurrogate(text[offset + count - 1]))
                throw new NotSupportedException("A text slice cannot split a surrogate pair.");
            return text.Substring(offset, count);
        }

        private static object? Unary<T>(object? value, Func<T, object> operation) =>
            value == null ? null : value is T typed ? operation(typed) : throw new NotSupportedException("Unsupported function argument type.");
    }
}
