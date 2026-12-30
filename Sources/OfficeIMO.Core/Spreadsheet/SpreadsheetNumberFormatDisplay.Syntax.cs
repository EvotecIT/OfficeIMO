using System.Globalization;
using System.Text;

namespace OfficeIMO.Spreadsheet {
    internal static partial class SpreadsheetNumberFormatDisplay {
        private static int CountScalingCommas(string formatCode) {
            int last = FindLastNumericPlaceholder(formatCode);
            if (last < 0 || last + 1 >= formatCode.Length) {
                return 0;
            }

            int count = 0;
            for (int i = last + 1; i < formatCode.Length; i++) {
                char ch = formatCode[i];
                if (char.IsWhiteSpace(ch)) {
                    continue;
                }

                if (ch == ',') {
                    count++;
                    continue;
                }

                break;
            }

            return count;
        }

        internal static string SelectNumberFormatSection(string formatCode, int preferredSection) =>
            SelectNumberFormatSection(formatCode, preferredSection, out _);

        internal static string SelectNumberFormatSection(string formatCode, int preferredSection, out int selectedSection) =>
            SelectNumberFormatSection(formatCode, preferredSection, value: null, out selectedSection);

        internal static string SelectNumberFormatSection(string formatCode, int preferredSection, double? value, out int selectedSection) {
            NumberFormatSections split = GetNumberFormatSections(formatCode);
            string[] sections = split.Sections;
            selectedSection = 0;
            if (sections.Length == 0) {
                return formatCode;
            }

            if (value.HasValue && split.HasConditions) {
                int fallbackSection = -1;
                for (int i = 0; i < sections.Length; i++) {
                    if (TryGetSectionCondition(sections[i], out string? op, out double threshold)) {
                        if (MatchesSectionCondition(value.Value, op!, threshold)) {
                            selectedSection = i;
                            return sections[i];
                        }
                    } else if (fallbackSection < 0) {
                        fallbackSection = i;
                    }
                }

                if (fallbackSection >= 0) {
                    selectedSection = fallbackSection;
                    return sections[fallbackSection];
                }
            }

            if (preferredSection >= 0 && preferredSection < sections.Length) {
                selectedSection = preferredSection;
                return sections[preferredSection];
            }

            return sections[0];
        }

        private sealed class NumberFormatSections {
            // 0 until scanned, then 1 without conditions or 2 with one. Split-only callers never scan.
            private int _conditions;

            internal NumberFormatSections(string[] sections) => Sections = sections;

            // Shared between callers; never modified after construction.
            internal string[] Sections { get; }

            internal bool HasConditions {
                get {
                    int conditions = Volatile.Read(ref _conditions);
                    if (conditions == 0) {
                        conditions = 1;
                        foreach (string section in Sections) {
                            if (TryGetSectionCondition(section, out _, out _)) { conditions = 2; break; }
                        }
                        Volatile.Write(ref _conditions, conditions);
                    }
                    return conditions == 2;
                }
            }
        }

        // A workbook uses a handful of format codes for many cells; split each code once.
        private static readonly OfficeIMO.Drawing.OfficeBoundedCache<string, NumberFormatSections> SectionCache =
            new OfficeIMO.Drawing.OfficeBoundedCache<string, NumberFormatSections>(1024, StringComparer.Ordinal);

        private const int MaximumCachedFormatCodeLength = 256;

        private static NumberFormatSections GetNumberFormatSections(string formatCode) {
            if (SectionCache.TryGetValue(formatCode, out NumberFormatSections? cached)) return cached;
            var created = new NumberFormatSections(SplitNumberFormatSectionsCore(formatCode));
            // Long codes are rare and unbounded in size; keep the cache to ordinary format codes.
            if (formatCode.Length <= MaximumCachedFormatCodeLength) SectionCache.TryAdd(formatCode, created);
            return created;
        }

        // A code too long to cache is split directly; the condition scan only serves cached entries.
        private static string[] SplitNumberFormatSections(string formatCode) => formatCode.Length > MaximumCachedFormatCodeLength
            ? SplitNumberFormatSectionsCore(formatCode) : GetNumberFormatSections(formatCode).Sections;

        private static string[] SplitNumberFormatSectionsCore(string formatCode) {
            var sections = new List<string>();
            var builder = new StringBuilder(Math.Min(formatCode.Length, 256));
            bool inQuote = false;
            for (int i = 0; i < formatCode.Length; i++) {
                char ch = formatCode[i];
                if (ch == '"') {
                    inQuote = !inQuote;
                    builder.Append(ch);
                    continue;
                }

                if (!inQuote && ch == '\\') {
                    builder.Append(ch);
                    if (i + 1 < formatCode.Length) {
                        builder.Append(formatCode[i + 1]);
                        i++;
                    }

                    continue;
                }

                if (!inQuote && ch == ';') {
                    sections.Add(builder.ToString());
                    // Excel has at most four sections. Never expand arbitrary trailing
                    // segments from an imported number format into an unbounded list.
                    if (sections.Count == 4) return sections.ToArray();
                    builder.Clear();
                    continue;
                }

                builder.Append(ch);
            }

            sections.Add(builder.ToString());
            return sections.ToArray();
        }

        private static bool TryGetSectionCondition(string section, out string? op, out double threshold) {
            op = null;
            threshold = 0D;
            int index = 0;
            while (index < section.Length) {
                while (index < section.Length && char.IsWhiteSpace(section[index])) {
                    index++;
                }

                if (index >= section.Length || section[index] != '[') {
                    return false;
                }

                int close = section.IndexOf(']', index + 1);
                if (close < 0) {
                    return false;
                }

                string token = section.Substring(index + 1, close - index - 1).Trim();
                if (TryParseSectionConditionToken(token, out op, out threshold)) {
                    return true;
                }

                index = close + 1;
            }

            return false;
        }

        private static bool TryParseSectionConditionToken(string token, out string? op, out double threshold) {
            op = null;
            threshold = 0D;
            string[] operators = { ">=", "<=", "<>", ">", "<", "=" };
            foreach (string candidate in operators) {
                if (!token.StartsWith(candidate, StringComparison.Ordinal)) {
                    continue;
                }

                string number = token.Substring(candidate.Length).Trim();
                if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(number, NumberStyles.Float, CultureInfo.InvariantCulture, out threshold)) {
                    op = candidate;
                    return true;
                }
            }

            return false;
        }

        // Digits that Excel does not show do not count, but a small value is not zero.
        private static bool IsThreshold(double value, double threshold) => Math.Abs(value - threshold) <= Math.Abs(threshold) * 1E-14D;

        private static bool MatchesSectionCondition(double value, string op, double threshold) =>
            op switch {
                ">=" => value >= threshold,
                "<=" => value <= threshold,
                "<>" => !IsThreshold(value, threshold),
                ">" => value > threshold,
                "<" => value < threshold,
                "=" => IsThreshold(value, threshold),
                _ => false
            };

        private static bool ContainsNumericPlaceholder(string formatCode)
            => formatCode.IndexOf('0') >= 0 || formatCode.IndexOf('#') >= 0 || formatCode.IndexOf('?') >= 0;

        private static bool IsZeroValue(double value) => Math.Abs(value) <= 0.0000000001D;

        private static bool HasOnlyOptionalDigitPlaceholders(string formatCode) {
            bool hasOptionalPlaceholder = false;
            for (int i = 0; i < formatCode.Length; i++) {
                if (formatCode[i] == LiteralPunctuationMarker && i + 1 < formatCode.Length) {
                    i++;
                    continue;
                }

                char ch = formatCode[i];
                if (ch == '0') {
                    return false;
                }

                if (ch == '#' || ch == '?') {
                    hasOptionalPlaceholder = true;
                }
            }

            return hasOptionalPlaceholder;
        }

        private static int CountPercentPlaceholders(string formatCode) {
            int count = 0;
            bool inQuote = false;
            for (int i = 0; i < formatCode.Length; i++) {
                char ch = formatCode[i];
                if (ch == '"') {
                    inQuote = !inQuote;
                    continue;
                }

                if (inQuote) {
                    continue;
                }

                if (ch == '\\' || ch == '_' || ch == '*') {
                    if (i + 1 < formatCode.Length) {
                        i++;
                    }

                    continue;
                }

                if (ch == '%') {
                    count++;
                }
            }

            return count;
        }

        private static string ApplyNumericAffixes(string formatCode, string numericText, System.Globalization.NumberFormatInfo numberFormat) {
            int first = FindFirstNumericPlaceholder(formatCode);
            int last = FindLastNumericPlaceholder(formatCode);
            if (first < 0 || last < first) {
                return CleanLiteralAffix(formatCode);
            }

            string prefix = CleanLiteralAffix(formatCode.Substring(0, first));
            string suffix = CleanLiteralAffix(formatCode.Substring(last + 1));
            string negative = numberFormat.NegativeSign;
            if (negative.Length > 0 && numericText.StartsWith(negative, StringComparison.Ordinal) && prefix.Length > 0
                && prefix[0] is '$' or '\u20AC' or '\u00A3') {
                return negative + prefix + numericText.Substring(negative.Length) + suffix;
            }
            return prefix + numericText + suffix;
        }

        private static int FindFirstNumericPlaceholder(string formatCode) {
            for (int i = 0; i < formatCode.Length; i++) {
                if (formatCode[i] == LiteralPunctuationMarker && i + 1 < formatCode.Length) {
                    i++;
                    continue;
                }

                if (IsNumericPlaceholder(formatCode[i])) {
                    return i;
                }
            }

            return -1;
        }

        private static int FindLastNumericPlaceholder(string formatCode) {
            for (int i = formatCode.Length - 1; i >= 0; i--) {
                if (i > 0 && formatCode[i - 1] == LiteralPunctuationMarker) {
                    i--;
                    continue;
                }

                if (IsNumericPlaceholder(formatCode[i])) {
                    return i;
                }
            }

            return -1;
        }

        private static bool IsNumericPlaceholder(char value) => value == '0' || value == '#' || value == '?';

        private static string CleanLiteralAffix(string value) {
            if (string.IsNullOrEmpty(value)) {
                return string.Empty;
            }

            var builder = new StringBuilder(value.Length);
            for (int i = 0; i < value.Length; i++) {
                char ch = value[i];
                if (ch == LiteralPunctuationMarker && i + 1 < value.Length) {
                    builder.Append(value[i + 1]);
                    i++;
                    continue;
                }

                if (ch == ',' || ch == '.') {
                    continue;
                }

                builder.Append(ch);
            }

            return builder.ToString();
        }

        internal static string StripNumberFormatDecorations(string formatCode) {
            var builder = new StringBuilder(formatCode.Length);
            bool inQuote = false;

            for (int i = 0; i < formatCode.Length; i++) {
                char ch = formatCode[i];
                if (ch == '"') {
                    inQuote = !inQuote;
                    continue;
                }

                if (inQuote && (ch == ',' || ch == '.')) {
                    builder.Append(LiteralPunctuationMarker).Append(ch);
                    continue;
                }

                if (inQuote && (IsNumericPlaceholder(ch) || ch is 'E' or 'e')) {
                    builder.Append(LiteralPunctuationMarker).Append(ch);
                    continue;
                }

                if (!inQuote && ch == '[') {
                    int close = formatCode.IndexOf(']', i + 1);
                    if (close >= 0) {
                        string token = formatCode.Substring(i + 1, close - i - 1);
                        if (token.All(c => c == 'h' || c == 'H' || c == 'm' || c == 'M' || c == 's' || c == 'S')) {
                            builder.Append('[').Append(token).Append(']');
                        } else if (TryGetBracketedCurrencySymbol(token, out string? symbol)) {
                            builder.Append(symbol);
                        }

                        i = close;
                        continue;
                    }
                }

                if (!inQuote && ch == '\\') {
                    if (i + 1 < formatCode.Length) {
                        char escaped = formatCode[i + 1];
                        if (escaped is ',' or '.' or 'E' or 'e' || IsNumericPlaceholder(escaped)) {
                            builder.Append(LiteralPunctuationMarker);
                        }

                        builder.Append(escaped);
                        i++;
                    }

                    continue;
                }

                if (!inQuote && (ch == '_' || ch == '*')) {
                    if (i + 1 < formatCode.Length) {
                        i++;
                    }
                    continue;
                }

                builder.Append(ch);
            }

            return builder.ToString();
        }

        private static bool TryGetBracketedCurrencySymbol(string token, out string? symbol) {
            symbol = null;
            if (token.Length < 2 || token[0] != '$') {
                return false;
            }

            string candidate = token.Substring(1);
            int cultureSeparator = candidate.IndexOf('-');
            if (cultureSeparator >= 0) {
                candidate = candidate.Substring(0, cultureSeparator);
            }

            if (candidate.Length == 0) {
                return false;
            }

            symbol = candidate;
            return true;
        }

    }
}
