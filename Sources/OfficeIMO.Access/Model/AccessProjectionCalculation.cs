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
            // A leading true division promotes the first operand before subsequent
            // operations. Later divisions of an integer or Currency expression
            // would require inference across operator precedence and are excluded.
            var type = first.DataType switch {
                AccessDataType.Single or AccessDataType.Double => AccessDataType.Double,
                AccessDataType.Int32 or AccessDataType.Currency => suffix.StartsWith("/", StringComparison.Ordinal)
                    ? AccessDataType.Double : first.DataType,
                _ => throw Invalid()
            };
            var terms = new List<(string, AccessColumn?, string?)>();
            string prefix = qualified ? $"[{first.Table.Name}].[" : "[";
            int position = 0;
            while (position < suffix.Length) {
                if (terms.Count >= 127) throw Invalid();
                int start = position;
                bool divisor = (type == AccessDataType.Int32 && suffix[position] == '\\') ||
                    (type == AccessDataType.Double && suffix[position] == '/');
                if (divisor || suffix[position] is '+' or '-' or '*') position++;
                else if (type == AccessDataType.Int32 && string.CompareOrdinal(suffix, position, " Mod ", 0, 5) == 0) {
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
                    // Preserve the projected type for UNION matching and designer bindings.
                    // DAO promotes Single arithmetic to Double and mixes Currency and Double
                    // differently for addition and multiplication.
                    if (field == null || (field.DataType != type &&
                        field.DataType is not (AccessDataType.Byte or AccessDataType.Int16 or AccessDataType.Int32) &&
                        !(type == AccessDataType.Double && field.DataType == AccessDataType.Single))) throw Invalid();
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
                if (divisor && (value == 0 || (type == AccessDataType.Int32 && position < suffix.Length && suffix[position] is not ('+' or '-'))))
                    throw Invalid();
                terms.Add((op, null, literal));
            }
            return new AccessProjectionCalculation(terms.ToArray(), type);
        }
    }
}
