using System.Globalization;
using System.Text;

namespace OfficeIMO.Access {
    // Keep references to columns, including operands that are not projected.
    // Rebuild qualified SQL from their current names after a schema rename.
    internal sealed class AccessProjectionCalculation {
        private readonly (string Operator, AccessColumn? Field, string? Literal)[] _terms;

        internal AccessDataType ResultType { get; }

        private AccessProjectionCalculation((string, AccessColumn?, string?)[] terms, AccessDataType resultType) {
            _terms = terms;
            ResultType = resultType;
        }

        internal IEnumerable<AccessColumn> Fields => _terms.Select(t => t.Field).OfType<AccessColumn>();

        internal string Sql(AccessSelect select) {
            var result = new StringBuilder();
            foreach (var term in _terms)
                result.Append(term.Operator).Append(term.Field == null ? term.Literal : select.Field(term.Field));
            return result.ToString();
        }

        internal static AccessProjectionCalculation Parse(AccessColumn first, string suffix, bool qualified) {
            NotSupportedException Invalid() => new NotSupportedException(
                "Use arithmetic on an Int32, Currency, Single or Double field with local numeric operands and positive literal divisors.");
            if (first.DataType is not (AccessDataType.Int32 or AccessDataType.Currency or AccessDataType.Single or AccessDataType.Double))
                throw Invalid();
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
                    if (field == null || field.DataType is not (AccessDataType.Byte or AccessDataType.Int16 or AccessDataType.Int32
                        or AccessDataType.Currency or AccessDataType.Single or AccessDataType.Double)) throw Invalid();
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
            return new AccessProjectionCalculation(terms.ToArray(), InferType(first.DataType, terms));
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

            // Integer division and Mod have different precedence. Keep their
            // existing integer-only grammar independent of floating arithmetic.
            if (terms.Any(t => t.Operator is "\\" or " Mod ")) {
                if (first != AccessDataType.Int32 || terms.Any(t => t.Operator == "/" ||
                    (t.Field != null && Numeric(t.Field.DataType) != AccessDataType.Int32)))
                    throw new NotSupportedException("Integer division and Mod require integer-only calculations.");
                return AccessDataType.Int32;
            }

            var product = Numeric(first);
            var sum = AccessDataType.Int32;
            foreach (var term in terms) {
                var operand = Numeric(term.Field?.DataType ?? AccessDataType.Int32);
                if (term.Operator == "*") product = Combine(product, operand, multiply: true);
                else if (term.Operator == "/") product = AccessDataType.Double;
                else {
                    sum = Combine(sum, product, multiply: false);
                    product = operand;
                }
            }
            return Combine(sum, product, multiply: false);
        }
    }
}
