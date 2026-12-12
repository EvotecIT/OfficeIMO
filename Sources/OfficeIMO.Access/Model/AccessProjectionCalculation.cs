using System.Globalization;
using System.Text;

namespace OfficeIMO.Access {
    // Keep references to columns, including operands that are not projected.
    // Rebuild qualified SQL from their current names after a schema rename.
    internal sealed class AccessProjectionCalculation {
        private readonly (string Operator, AccessColumn? Field, string? Literal)[] _terms;

        private AccessProjectionCalculation((string, AccessColumn?, string?)[] terms) => _terms = terms;

        internal IEnumerable<AccessColumn> Fields => _terms.Select(t => t.Field).OfType<AccessColumn>();

        internal string Sql(AccessSelect select) {
            var result = new StringBuilder();
            foreach (var term in _terms)
                result.Append(term.Operator).Append(term.Field == null ? term.Literal : select.Field(term.Field));
            return result.ToString();
        }

        internal static AccessProjectionCalculation Parse(AccessColumn first, string suffix, bool qualified) {
            NotSupportedException Invalid() => new NotSupportedException(
                "Start with an Int32 field. Use local Byte, Int16 or Int32 operands, nonnegative integer literals and positive literal divisors.");
            if (first.DataType != AccessDataType.Int32) throw Invalid();
            var terms = new List<(string, AccessColumn?, string?)>();
            string prefix = qualified ? $"[{first.Table.Name}].[" : "[";
            int position = 0;
            while (position < suffix.Length) {
                if (terms.Count >= 127) throw Invalid();
                int start = position;
                bool divisor = suffix[position] == '\\';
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
                    if (field == null || field.DataType is not (AccessDataType.Byte or AccessDataType.Int16 or AccessDataType.Int32)) throw Invalid();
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
                if (divisor && (value == 0 || (position < suffix.Length && suffix[position] is not ('+' or '-'))))
                    throw Invalid();
                terms.Add((op, null, literal));
            }
            return new AccessProjectionCalculation(terms.ToArray());
        }
    }
}
