using System.Globalization;
using System.Text;

namespace OfficeIMO.Access {
    public sealed partial class AccessExpression {
        private static string FormatNumberMask(object? value, string pattern, CultureInfo culture) {
            var sections = new List<NumberSection>();
            int position = 0;
            while (true) {
                if (sections.Count == 4) throw InvalidNumberMask();
                sections.Add(ReadNumberSection(pattern, ref position));
                if (position == pattern.Length) break;
                position++; // Unquoted section separator.
            }

            var positive = sections[0];
            if (positive.Mask == null || (sections.Count > 1 && sections[1].Mask == null && !sections[1].Empty))
                throw InvalidNumberMask();
            if (value == null) return sections.Count == 4 ? sections[3].Render(0, culture) : "";
            if (value is bool flag) value = flag ? -1 : 0;
            bool negative = value switch {
                int integer => integer < 0,
                float single => single < 0,
                double real => real < 0,
                decimal amount => amount < 0,
                _ => throw new NotSupportedException("This format requires a number.")
            };

            bool explicitNegative = negative && sections.Count > 1 && !sections[1].Empty;
            var section = explicitNegative ? sections[1] : positive;
            // Access selects the zero section after rounding at the chosen precision.
            // A literal sentinel distinguishes rounded zero from any formatted magnitude.
            string digits = section.Magnitude((IFormattable)value, culture);
            if (digits == "Z")
                return (sections.Count > 2 && !sections[2].Empty ? sections[2] : positive).Render(0, culture);
            string sign = negative && !explicitNegative ? culture.NumberFormat.NegativeSign : "";
            return sign + section.Prefix + digits + section.Suffix;
        }

        private sealed class NumberSection {
            internal string Prefix = "";
            internal string? Mask;
            internal string Suffix = "";
            internal bool Empty;
            internal int Optional;

            internal string Render(IFormattable value, CultureInfo culture) =>
                Mask == null ? Prefix : Prefix + Magnitude(value, culture, detectZero: false) + Suffix;

            internal string Magnitude(IFormattable value, CultureInfo culture, bool detectZero = true) {
                string digits = value.ToString(Mask + ";" + Mask + (detectZero ? ";'Z'" : ""), culture);
                if (Optional == 0 || digits == "Z") return digits;
                // Optional fractions retain the decimal separator, even for whole values.
                int end = digits.Length - (Mask!.EndsWith("%", StringComparison.Ordinal) ? culture.NumberFormat.PercentSymbol.Length : 0);
                int trim = 0;
                while (trim < Optional && digits[end - trim - 1] == '0') trim++;
                return digits.Remove(end - trim, trim);
            }
        }

        private static NumberSection ReadNumberSection(string pattern, ref int position) {
            var section = new NumberSection();
            int start = position;
            var text = new StringBuilder();
            while (position < pattern.Length && pattern[position] != ';') {
                char c = pattern[position];
                if (c == '"') {
                    int end = pattern.IndexOf('"', ++position);
                    if (end < 0) throw InvalidNumberMask();
                    text.Append(pattern, position, end - position);
                    position = end + 1;
                } else if (c is ' ' or '-' or '+' or '(' or ')') {
                    text.Append(c);
                    position++;
                } else {
                    if (section.Mask != null) throw InvalidNumberMask();
                    section.Prefix = text.ToString();
                    text.Clear();
                    int first = position;
                    if (c == '#') {
                        if (pattern.IndexOf("#,##0", position, StringComparison.Ordinal) != position) throw InvalidNumberMask();
                        position += 5;
                    } else {
                        while (position < pattern.Length && pattern[position] == '0') position++;
                        if (position - first is < 1 or > 10) throw InvalidNumberMask();
                    }
                    int fraction = position;
                    if (position < pattern.Length && pattern[position] == '.') {
                        position++;
                        while (position < pattern.Length && pattern[position] == '0') position++;
                        int optional = position;
                        while (position < pattern.Length && pattern[position] == '#') position++;
                        section.Optional = position - optional;
                        if (position - fraction is < 2 or > 11) throw InvalidNumberMask();
                    }
                    section.Mask = pattern.Substring(first, fraction - first) +
                        pattern.Substring(fraction, position - fraction).Replace('#', '0');
                    if (position < pattern.Length && pattern[position] == '%') {
                        section.Mask += "%";
                        position++;
                    }
                }
            }
            section.Empty = position == start;
            if (section.Mask == null) section.Prefix = text.ToString();
            else section.Suffix = text.ToString();
            return section;
        }

        private static NotSupportedException InvalidNumberMask() => new NotSupportedException("Unsupported Access numeric format string.");
    }
}
