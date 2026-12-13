using System.Globalization;
using System.Text;

namespace OfficeIMO.Access {
    // Keep references to columns, including operands that are not projected.
    // Rebuild qualified SQL from their current names after a schema rename.
    internal sealed class AccessProjectionCalculation {
        private readonly (string Operator, AccessColumn? Field, string? Literal)[] _terms;

        private readonly string[] _functions;
        internal AccessDataType ResultType { get; }

        private AccessProjectionCalculation((string, AccessColumn?, string?)[] terms, string[] functions, AccessDataType resultType) {
            _terms = terms;
            _functions = functions;
            ResultType = resultType;
        }

        internal IEnumerable<AccessColumn> Fields => _terms.Select(t => t.Field).OfType<AccessColumn>();

        internal string Sql(AccessSelect select, AccessColumn first) {
            var result = new StringBuilder();
            foreach (string function in _functions) result.Append(function).Append('(');
            result.Append(select.Field(first));
            foreach (var term in _terms)
                result.Append(term.Operator).Append(term.Field == null ? term.Literal : select.Field(term.Field));
            return result.Append(')', _functions.Length).ToString();
        }

        // The same restricted syntax is used for authored expressions and native query records.
        internal static string Unwrap(string expression, out string[] functions) {
            var names = new List<string>();
            while (expression.Length >= 5 && expression[expression.Length - 1] == ')') {
                int open = expression.IndexOf('(');
                if (open is < 3 or > 6) break;
                string name = expression.Substring(0, open).ToUpperInvariant() switch {
                    "ABS" => "Abs", "FIX" => "Fix", "INT" => "Int", "SGN" => "Sgn",
                    "LEN" => "Len", "TRIM" => "Trim", "LTRIM" => "LTrim", "RTRIM" => "RTrim",
                    "UCASE" => "UCase", "LCASE" => "LCase", "YEAR" => "Year", "MONTH" => "Month",
                    "DAY" => "Day", "HOUR" => "Hour", "MINUTE" => "Minute", "SECOND" => "Second", _ => ""
                };
                if (name.Length == 0) break;
                if (names.Count >= 32) throw new NotSupportedException("The calculation exceeds the nesting limit.");
                names.Add(name);
                expression = expression.Substring(open + 1, expression.Length - open - 2);
            }
            functions = names.ToArray();
            return expression;
        }

        internal static AccessProjectionCalculation Parse(AccessColumn first, string suffix, bool qualified, string[] functions) {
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
            var type = terms.Count == 0 ? first.DataType : InferType(first.DataType, terms);
            for (int i = functions.Length - 1; i >= 0; i--) {
                type = ApplyFunction(functions[i], type);
            }
            return new AccessProjectionCalculation(terms.ToArray(), functions, type);
        }

        private static bool IsNumeric(AccessDataType type) => type is AccessDataType.Byte or AccessDataType.Int16
            or AccessDataType.Int32 or AccessDataType.Boolean or AccessDataType.Currency or AccessDataType.Single or AccessDataType.Double;

        private static AccessDataType ApplyFunction(string function, AccessDataType input) {
            switch (input) {
                case AccessDataType.ShortText:
                    if (function == "Len") return AccessDataType.Int32;
                    if (function is "Trim" or "LTrim" or "RTrim" or "UCase" or "LCase") return input;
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
            List<(string Operator, AccessColumn? Field, string? Literal)> terms) {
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
