using System.Globalization;
using System.Text;

namespace OfficeIMO.Access {
    // Keep references to columns, including operands that are not projected.
    // Rebuild qualified SQL from their current names after a schema rename.
    internal sealed class AccessProjectionCalculation {
        private readonly (string Operator, AccessColumn? Field, string? Literal)[] _terms;

        internal readonly struct Function {
            internal readonly string Name;
            private readonly int? _argument;
            private readonly int? _length;

            internal Function(string name, ref string body) {
                Name = name;
                _argument = _length = null;
                if (name is not ("Left" or "Right" or "Mid")) return;
                int last = TakeLiteral(ref body);
                if (name == "Mid" && body.Length > 0 && body[body.Length - 1] is >= '0' and <= '9') {
                    _length = last;
                    last = TakeLiteral(ref body);
                }
                if (name == "Mid" && last == 0) throw new NotSupportedException("Mid starts at position one.");
                _argument = last;
            }

            // Consume only trailing comma-delimited integers. Bracketed names
            // and inner calls may themselves contain commas.
            private static int TakeLiteral(ref string body) {
                int comma = body.LastIndexOf(',');
                if (comma < 1 || !int.TryParse(body.Substring(comma + 1).Trim(), NumberStyles.None,
                    CultureInfo.InvariantCulture, out int value))
                    throw new NotSupportedException("Use nonnegative integer literals for substring arguments.");
                body = body.Substring(0, comma).TrimEnd();
                return value;
            }

            internal void Close(StringBuilder result) {
                if (_argument is int argument) result.Append(',').Append(argument.ToString(CultureInfo.InvariantCulture));
                if (_length is int length) result.Append(',').Append(length.ToString(CultureInfo.InvariantCulture));
                result.Append(')');
            }
        }

        private readonly Function[] _functions;
        internal AccessDataType ResultType(AccessColumn first) {
            var type = _terms.Length == 0 ? first.DataType : InferType(first.DataType, _terms);
            for (int i = _functions.Length - 1; i >= 0; i--)
                type = ApplyFunction(_functions[i].Name, type);
            return type;
        }

        private AccessProjectionCalculation((string, AccessColumn?, string?)[] terms, Function[] functions) {
            _terms = terms;
            _functions = functions;
        }

        internal IEnumerable<AccessColumn> Fields => _terms.Select(t => t.Field).OfType<AccessColumn>();

        internal string Sql(AccessSelect select, AccessColumn first) {
            var result = new StringBuilder();
            foreach (var function in _functions) result.Append(function.Name).Append('(');
            result.Append(select.Field(first));
            foreach (var term in _terms)
                result.Append(term.Operator).Append(term.Field == null ? term.Literal : select.Field(term.Field));
            for (int i = _functions.Length - 1; i >= 0; i--) _functions[i].Close(result);
            return result.ToString();
        }

        // The same restricted syntax is used for authored expressions and native query records.
        internal static string Unwrap(string expression, out Function[] functions) {
            var calls = new List<Function>();
            while (expression.Length >= 5 && expression[expression.Length - 1] == ')') {
                int open = expression.IndexOf('(');
                if (open is < 3 or > 6) break;
                string name = expression.Substring(0, open).ToUpperInvariant() switch {
                    "ABS" => "Abs", "FIX" => "Fix", "INT" => "Int", "SGN" => "Sgn",
                    "LEFT" => "Left", "RIGHT" => "Right", "MID" => "Mid",
                    "LEN" => "Len", "TRIM" => "Trim", "LTRIM" => "LTrim", "RTRIM" => "RTrim",
                    "UCASE" => "UCase", "LCASE" => "LCase", "YEAR" => "Year", "MONTH" => "Month",
                    "DAY" => "Day", "HOUR" => "Hour", "MINUTE" => "Minute", "SECOND" => "Second", _ => ""
                };
                if (name.Length == 0) break;
                if (calls.Count >= 32) throw new NotSupportedException("The calculation exceeds the nesting limit.");
                expression = expression.Substring(open + 1, expression.Length - open - 2);
                calls.Add(new Function(name, ref expression));
            }
            functions = calls.ToArray();
            return expression;
        }

        internal static AccessProjectionCalculation Parse(AccessColumn first, string suffix, bool qualified, Function[] functions) {
            NotSupportedException Invalid() => new NotSupportedException(
                "Use local numeric or Yes/No operands and positive literal divisors.");
            if (suffix.Length != 0 && !IsNumeric(first.DataType)) throw Invalid();
            var terms = new List<(string, AccessColumn?, string?)>();
            string prefix = qualified ? $"[{first.Table.Name}].[" : "[";
            int position = 0;
            while (position < suffix.Length) {
                if (terms.Count >= 127) throw Invalid();
                int start = position;
                bool divisor = suffix[position] is '\\' or '/';
                if (divisor || suffix[position] is '+' or '-' or '*') position++;
                else if (string.CompareOrdinal(suffix, position, " Mod ", 0, 5) == 0) {
                    divisor = true;
                    position += 5;
                } else throw Invalid();
                string op = suffix.Substring(start, position - start);
                if (!divisor && string.CompareOrdinal(suffix, position, prefix, 0, prefix.Length) == 0) {
                    position += prefix.Length;
                    int end = suffix.IndexOf(']', position);
                    if (end <= position || end - position > 64) throw Invalid();
                    string name = suffix.Substring(position, end - position);
                    var field = first.Table.Columns.FirstOrDefault(c => c.Name == name);
                    if (field == null || !IsNumeric(field.DataType)) throw Invalid();
                    AccessNativeWriter.ValidateName(field.Name);
                    terms.Add((op, field, null));
                    position = end + 1;
                    continue;
                }

                start = position;
                while (position < suffix.Length && suffix[position] is >= '0' and <= '9') position++;
                int length = position - start;
                if (length is < 1 or > 10 || (length > 1 && suffix[start] == '0')) throw Invalid();
                string literal = suffix.Substring(start, length);
                if (!int.TryParse(literal, NumberStyles.None, CultureInfo.InvariantCulture, out int value)) throw Invalid();
                // Reject computed divisors such as [Code]\2*0.
                if (divisor && (value == 0 || (op != "/" && position < suffix.Length && suffix[position] is not ('+' or '-'))))
                    throw Invalid();
                terms.Add((op, null, literal));
            }
            var calculation = new AccessProjectionCalculation(terms.ToArray(), functions);
            calculation.ResultType(first);
            return calculation;
        }

        private static bool IsNumeric(AccessDataType type) => type is AccessDataType.Byte or AccessDataType.Int16
            or AccessDataType.Int32 or AccessDataType.Boolean or AccessDataType.Currency or AccessDataType.Single or AccessDataType.Double;

        private static AccessDataType ApplyFunction(string function, AccessDataType input) {
            switch (input) {
                case AccessDataType.ShortText:
                    if (function == "Len") return AccessDataType.Int32;
                    if (function is "Trim" or "LTrim" or "RTrim" or "UCase" or "LCase" or "Left" or "Right" or "Mid") return input;
                    break;
                case AccessDataType.DateTime:
                    if (function is "Year" or "Month" or "Day" or "Hour" or "Minute" or "Second") return AccessDataType.Int16;
                    break;
                case var _ when IsNumeric(input):
                    if (function == "Abs") return AccessDataType.Double;
                    if (function == "Sgn") return AccessDataType.Int16;
                    if (function is "Fix" or "Int") return input switch {
                        AccessDataType.Boolean => AccessDataType.Int16,
                        AccessDataType.Byte => AccessDataType.Int32,
                        AccessDataType.Single => AccessDataType.Double,
                        _ => input
                    };
                    break;
            }
            throw new NotSupportedException($"Cannot project {function} over {input}.");
        }

        // Infer metadata only. In DAO a Currency operand wins over Double for
        // addition and subtraction, but Double wins for multiplication.
        private static AccessDataType InferType(AccessDataType first,
            IReadOnlyList<(string Operator, AccessColumn? Field, string? Literal)> terms) {
            static AccessDataType Numeric(AccessDataType type) => type switch {
                AccessDataType.Single or AccessDataType.Double => AccessDataType.Double,
                AccessDataType.Currency => AccessDataType.Currency,
                _ => AccessDataType.Int32
            };
            static AccessDataType Combine(AccessDataType left, AccessDataType right, bool multiply) {
                if (left == AccessDataType.Int32) return right;
                if (right == AccessDataType.Int32 || left == right) return left;
                return multiply ? AccessDataType.Double : AccessDataType.Currency;
            }

            var product = Numeric(first);
            var sum = AccessDataType.Int32;
            foreach (var term in terms) {
                var operand = Numeric(term.Field?.DataType ?? AccessDataType.Int32);
                if (term.Operator == "*") product = Combine(product, operand, multiply: true);
                else if (term.Operator == "/") product = AccessDataType.Double;
                // The grammar requires a positive literal ending the product here.
                // DAO converts only this term, leaving earlier summands intact.
                else if (term.Operator is "\\" or " Mod ") product = AccessDataType.Int32;
                else {
                    sum = Combine(sum, product, multiply: false);
                    product = operand;
                }
            }
            return Combine(sum, product, multiply: false);
        }
    }
}
