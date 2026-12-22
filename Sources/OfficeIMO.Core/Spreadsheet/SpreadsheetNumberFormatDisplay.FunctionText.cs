using System.Globalization;
using System.Text;

namespace OfficeIMO.Spreadsheet;

/// <summary>
/// Formats a number the way TEXT returns it: every placeholder keeps its width, the minus sign precedes the section's
/// literals, and General fits eleven characters. Cell display drops the padding, which its callers lay out themselves.
/// </summary>
internal static partial class SpreadsheetNumberFormatDisplay {
    private enum TextFormatItemKind : byte { Digit, Point, Exponent, Literal }

    private readonly struct TextFormatItem {
        internal TextFormatItem(TextFormatItemKind kind, char placeholder = '\0', string text = "") {
            Kind = kind;
            Placeholder = placeholder;
            Text = text;
        }
        internal TextFormatItemKind Kind { get; }
        /// <summary><c>0</c>, <c>#</c> or <c>?</c>; for an exponent, the sign written after its letter.</summary>
        internal char Placeholder { get; }
        internal string Text { get; }
    }

    /// <summary>Formats a number for TEXT in invariant culture, with <see cref="JoinAdjacentQuotes"/> applied to its
    /// format, or returns null for a format whose result is not known.</summary>
    internal static string? FormatFunctionText(double value, string formatCode) {
        if (double.IsNaN(value) || double.IsInfinity(value)) return null;
        string section = SelectNumberFormatSection(formatCode, value < 0 ? 1 : value == 0 ? 2 : 0, value, out int selected);
        if (TryGetSectionCondition(section, out string? op, out double threshold) && !MatchesSectionCondition(value, op!, threshold)) {
            // No section accepts the value. A single conditional section leaves the others General.
            return SplitNumberFormatSections(formatCode).Length == 1 ? FormatGeneralFunctionText(value) : null;
        }
        if (section.Length == 0) return string.Empty;
        string sign = value < 0 && selected != 1 ? "-" : string.Empty;
        double magnitude = Math.Abs(value);
        if (string.Equals(WithoutLeadingDirectives(section), "General", StringComparison.OrdinalIgnoreCase)) return sign + FormatGeneralFunctionText(magnitude);
        if (TryFindGeneralToken(section, out _)) return FormatNumericValue(value, formatCode);

        SpreadsheetNumberFormatSyntax syntax = SpreadsheetNumberFormatSyntax.Parse(section);
        if (!syntax.IsValid || !TryReadTextFormatItems(syntax, out List<TextFormatItem> items, out int percents,
            out int scalingCommas, out bool grouped, out bool fraction)) return null;
        bool scientific = items.Any(item => item.Kind == TextFormatItemKind.Exponent);
        if (magnitude != 0) magnitude *= Math.Pow(100, percents);
        if (!scientific) magnitude /= Math.Pow(1000, scalingCommas);
        if (double.IsNaN(magnitude) || double.IsInfinity(magnitude)) return null;
        string? text = fraction ? FormatFractionFunctionText(magnitude, items)
            : scientific ? FormatScientificFunctionText(magnitude, items, grouped)
            : FormatFixedFunctionText(magnitude, items, grouped);
        return text == null ? null : sign + text;
    }

    // "h""I" is two quoted texts side by side in a number format, not one with a quote in it.
    internal static string JoinAdjacentQuotes(string formatCode) {
        if (formatCode.IndexOf("\"\"", StringComparison.Ordinal) < 0) return formatCode;
        var joined = new StringBuilder(formatCode.Length);
        for (int index = 0; index < formatCode.Length; index++) {
            if (formatCode[index] == '\\' && index + 1 < formatCode.Length) joined.Append(formatCode[index++]);
            else if (formatCode[index] == '"' && index + 1 < formatCode.Length && formatCode[index + 1] == '"') { index++; continue; }
            joined.Append(formatCode[index]);
        }
        return joined.ToString();
    }

    /// <summary>Writes AM/PM in capitals, as TEXT prints it whichever case the format uses. A/P keeps its case.</summary>
    internal static string CapitalizeMeridiem(string section) {
        if (section.IndexOf("am/pm", StringComparison.OrdinalIgnoreCase) < 0) return section;
        SpreadsheetNumberFormatSyntax syntax = SpreadsheetNumberFormatSyntax.Parse(section);
        for (int index = 0; index < syntax.Tokens.Count; index++) {
            if (!TryReadMeridiem(syntax, index, out string marker, out int last) || marker.Length != 5) continue;
            int position = syntax.Tokens[index].Position;
            section = section.Substring(0, position) + "AM/PM" + section.Substring(position + 5);
            index = last;
        }
        return section;
    }

    private static bool TryReadTextFormatItems(SpreadsheetNumberFormatSyntax syntax, out List<TextFormatItem> items,
        out int percents, out int scalingCommas, out bool grouped, out bool fraction) {
        items = new List<TextFormatItem>();
        percents = scalingCommas = 0;
        grouped = fraction = false;
        bool point = false, exponent = false, digits = false;
        IReadOnlyList<SpreadsheetNumberFormatToken> tokens = syntax.Tokens;
        for (int index = 0; index < tokens.Count; index++) {
            SpreadsheetNumberFormatToken token = tokens[index];
            switch (token.Kind) {
                case SpreadsheetNumberFormatTokenKind.Placeholder:
                    foreach (char placeholder in token.Text) items.Add(new TextFormatItem(TextFormatItemKind.Digit, placeholder));
                    digits = true;
                    break;
                case SpreadsheetNumberFormatTokenKind.DecimalSeparator:
                    if (point || exponent) return false;
                    point = true;
                    items.Add(new TextFormatItem(TextFormatItemKind.Point));
                    break;
                case SpreadsheetNumberFormatTokenKind.GroupSeparator:
                    // A comma groups between digits; before the first one it is text.
                    if (point || exponent) return false;
                    if (digits) grouped = true;
                    else items.Add(new TextFormatItem(TextFormatItemKind.Literal, text: ","));
                    break;
                case SpreadsheetNumberFormatTokenKind.ScalingSeparator:
                    if (!digits) return false;
                    scalingCommas++;
                    break;
                case SpreadsheetNumberFormatTokenKind.Percent:
                    percents++;
                    items.Add(new TextFormatItem(TextFormatItemKind.Literal, text: "%"));
                    break;
                case SpreadsheetNumberFormatTokenKind.Currency:
                    items.Add(new TextFormatItem(TextFormatItemKind.Literal, text: token.Value));
                    break;
                case SpreadsheetNumberFormatTokenKind.Literal:
                    if (token.Text[0] != '*') items.Add(new TextFormatItem(TextFormatItemKind.Literal, text: token.Text[0] == '_' ? " " : token.Value));
                    break;
                case SpreadsheetNumberFormatTokenKind.BracketedDirective:
                    if (!IsColorDirective(token.Value) && !TryGetSectionCondition(token.Text, out _, out _)) return false;
                    break;
                case SpreadsheetNumberFormatTokenKind.Other:
                    if (token.Text is "E" or "e" && index + 1 < tokens.Count && tokens[index + 1].Text is "+" or "-") {
                        if (!digits || exponent) return false;
                        exponent = true;
                        items.Add(new TextFormatItem(TextFormatItemKind.Exponent, tokens[++index].Text[0], token.Text));
                        break;
                    }
                    if (token.Text == "/") {
                        if (fraction || point) return false;
                        fraction = true;
                    }
                    items.Add(new TextFormatItem(TextFormatItemKind.Literal, text: token.Text));
                    break;
                default:
                    return false;
            }
        }
        return !fraction || !exponent && !grouped && percents == 0 && scalingCommas == 0;
    }

    // A color or a condition, as in [Red]General, does not change the text.
    private static string WithoutLeadingDirectives(string section) {
        while (section.Length > 0 && section[0] == '[' && section.IndexOf(']') is int end && end > 0
            && (IsColorDirective(section.Substring(1, end - 1)) || TryGetSectionCondition(section.Substring(0, end + 1), out _, out _))) section = section.Substring(end + 1);
        return section;
    }

    private static bool IsColorDirective(string directive) =>
        new[] { "Black", "Blue", "Cyan", "Green", "Magenta", "Red", "White", "Yellow" }.Contains(directive, StringComparer.OrdinalIgnoreCase)
        || directive.StartsWith("Color", StringComparison.OrdinalIgnoreCase)
            && int.TryParse(directive.Substring(5), NumberStyles.None, CultureInfo.InvariantCulture, out int color) && color is >= 1 and <= 56;

    private static string FormatFixedFunctionText(double magnitude, List<TextFormatItem> items, bool grouped) {
        int point = items.FindIndex(item => item.Kind == TextFormatItemKind.Point);
        int integerEnd = point < 0 ? items.Count : point;
        int decimals = 0;
        for (int index = integerEnd; index < items.Count; index++) if (items[index].Kind == TextFormatItemKind.Digit) decimals++;
        (string whole, string fraction) = RoundToDigits(magnitude, decimals);
        var text = new StringBuilder();
        AppendIntegerDigits(text, items, 0, integerEnd, whole, grouped, minimumDigits: false);
        // A format such as .00 has no place for whole digits, but only a zero is left out.
        if (point >= 0 && !items.Take(integerEnd).Any(item => item.Kind == TextFormatItemKind.Digit)) text.Append(whole.TrimStart('0'));
        AppendFractionDigits(text, items, integerEnd, items.Count, fraction);
        return text.ToString();
    }

    private static string? FormatScientificFunctionText(double magnitude, List<TextFormatItem> items, bool grouped) {
        int marker = items.FindIndex(item => item.Kind == TextFormatItemKind.Exponent);
        int point = items.FindIndex(item => item.Kind == TextFormatItemKind.Point);
        int integerEnd = point < 0 ? marker : point;
        int step = 0, decimals = 0, exponentDigits = 0;
        for (int index = 0; index < items.Count; index++) {
            if (items[index].Kind != TextFormatItemKind.Digit) continue;
            if (index < integerEnd) step++; else if (index < marker) decimals++; else exponentDigits++;
        }
        if (step == 0 || exponentDigits == 0) return null;

        // The exponent is a multiple of the number of integer placeholders.
        int exponent = 0;
        string whole = "0", fraction = new string('0', decimals);
        if (magnitude != 0) {
            string digits = magnitude.ToString("E14", CultureInfo.InvariantCulture);
            int power = int.Parse(digits.Substring(digits.IndexOf('E') + 1), CultureInfo.InvariantCulture);
            exponent = (int)Math.Floor(power / (double)step) * step;
            string significant = digits.Substring(0, 1) + digits.Substring(2, 14);
            (whole, fraction) = RoundDigits(significant, power - exponent + 1, decimals);
            if (whole.Length > step) {
                exponent += step;
                (whole, fraction) = RoundDigits(significant, power - exponent + 1, decimals);
            }
        }
        var text = new StringBuilder();
        AppendIntegerDigits(text, items, 0, integerEnd, whole, grouped, minimumDigits: magnitude == 0, padWithZeros: magnitude == 0);
        AppendFractionDigits(text, items, integerEnd, marker, fraction);
        text.Append(items[marker].Text);
        // The sign stays with the exponent's digits when text separates them from the letter.
        int first = marker + 1;
        while (items[first].Kind != TextFormatItemKind.Digit) text.Append(items[first++].Text);
        if (exponent < 0) text.Append('-');
        else if (items[marker].Placeholder == '+') text.Append('+');
        AppendIntegerDigits(text, items, first, items.Count, Math.Abs(exponent).ToString(CultureInfo.InvariantCulture), false, minimumDigits: true);
        return text.ToString();
    }

    /// <summary>Formats a whole number, a space and a fraction of question marks, such as <c># ??/??</c>.</summary>
    private static string? FormatFractionFunctionText(double magnitude, List<TextFormatItem> items) {
        int slash = items.FindIndex(item => item.Kind == TextFormatItemKind.Literal && item.Text == "/");
        int numerator = slash;
        while (numerator > 0 && items[numerator - 1].Kind == TextFormatItemKind.Digit && items[numerator - 1].Placeholder == '?') numerator--;
        int denominator = slash + 1;
        while (denominator < items.Count && items[denominator].Kind == TextFormatItemKind.Digit && items[denominator].Placeholder == '?') denominator++;
        int numeratorWidth = slash - numerator, denominatorWidth = denominator - slash - 1;
        if (denominator != items.Count || numeratorWidth == 0 || denominatorWidth is 0 or > 3 || numerator < 2
            || items[numerator - 1].Kind != TextFormatItemKind.Literal || items[numerator - 1].Text != " "
            || magnitude >= 1e9) return null;
        for (int index = 0; index < numerator - 1; index++)
            if (items[index].Kind != TextFormatItemKind.Digit || items[index].Placeholder == '?') return null;

        double whole = Math.Floor(magnitude), rest = magnitude - whole;
        int limit = (int)Math.Pow(10, denominatorWidth) - 1, top = 0, bottom = 1;
        double closest = double.MaxValue;
        for (int candidate = 1; candidate <= limit; candidate++) {
            double nearest = Math.Round(rest * candidate, MidpointRounding.AwayFromZero);
            double difference = Math.Abs(rest - nearest / candidate);
            if (difference >= closest - 1e-12) continue;
            closest = difference;
            top = (int)nearest;
            bottom = candidate;
        }
        if (top == bottom) { whole++; top = 0; }
        string numeratorText = top.ToString(CultureInfo.InvariantCulture);
        if (numeratorText.Length > numeratorWidth) return null;
        var text = new StringBuilder();
        string wholeText = whole == 0 && top != 0 ? string.Empty : whole.ToString("F0", CultureInfo.InvariantCulture);
        AppendIntegerDigits(text, items, 0, numerator - 1, wholeText, grouped: false, minimumDigits: false);
        if (top == 0) return text.Append(' ', numeratorWidth + denominatorWidth + 2).ToString();
        return text.Append(' ').Append(numeratorText.PadLeft(numeratorWidth)).Append('/')
            .Append(bottom.ToString(CultureInfo.InvariantCulture).PadRight(denominatorWidth)).ToString();
    }

    /// <summary>General in at most eleven characters besides the sign, falling back to a six-digit exponent form.</summary>
    private static string FormatGeneralFunctionText(double value) {
        if (value == 0) return "0";
        string sign = value < 0 ? "-" : string.Empty;
        double magnitude = Math.Abs(value);
        if (magnitude < 1e11) {
            int wholeDigits = magnitude < 1 ? 1 : RoundToDigits(Math.Floor(magnitude), 0).Whole.Length;
            (string whole, string fraction) = RoundToDigits(magnitude, Math.Max(0, 10 - wholeDigits));
            fraction = fraction.TrimEnd('0');
            string plain = (whole.Length == 0 ? "0" : whole) + (fraction.Length == 0 ? string.Empty : "." + fraction);
            // A small number moves to an exponent when its decimals do not show all of its digits.
            bool complete = magnitude >= 1e-4 || double.Parse(plain, CultureInfo.InvariantCulture)
                == double.Parse(magnitude.ToString("G15", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
            if (complete && whole.Length <= 11) return sign + plain;
        }
        string digits = magnitude.ToString("E14", CultureInfo.InvariantCulture);
        int power = int.Parse(digits.Substring(digits.IndexOf('E') + 1), CultureInfo.InvariantCulture);
        (string first, string rest) = RoundDigits(digits.Substring(0, 1) + digits.Substring(2, 14), 1, 5);
        if (first.Length > 1) { first = "1"; power++; }
        rest = rest.TrimEnd('0');
        return sign + first + (rest.Length == 0 ? string.Empty : "." + rest) + "E" + (power < 0 ? "-" : "+")
            + Math.Abs(power).ToString("00", CultureInfo.InvariantCulture);
    }

    /// <summary>Rounds to a number of decimals from the fifteen digits Excel keeps. A whole part of zero is empty.</summary>
    private static (string Whole, string Fraction) RoundToDigits(double magnitude, int decimals) {
        if (magnitude == 0) return (string.Empty, new string('0', decimals));
        string digits = magnitude.ToString("E14", CultureInfo.InvariantCulture);
        int power = int.Parse(digits.Substring(digits.IndexOf('E') + 1), CultureInfo.InvariantCulture);
        return RoundDigits(digits.Substring(0, 1) + digits.Substring(2, 14), power + 1, decimals);
    }

    private static (string Whole, string Fraction) RoundDigits(string digits, int pointPosition, int decimals) {
        if (pointPosition < 0) { digits = new string('0', -pointPosition) + digits; pointPosition = 0; }
        digits = "0" + digits;
        pointPosition++;
        int length = pointPosition + decimals;
        if (digits.Length <= length) digits = digits.PadRight(length, '0');
        else {
            bool up = digits[length] >= '5';
            char[] kept = digits.Substring(0, length).ToCharArray();
            for (int index = length - 1; up && index >= 0; index--) {
                up = kept[index] == '9';
                kept[index] = up ? '0' : (char)(kept[index] + 1);
            }
            digits = new string(kept);
        }
        return (digits.Substring(0, pointPosition).TrimStart('0'), digits.Substring(pointPosition));
    }

    private static void AppendIntegerDigits(StringBuilder text, List<TextFormatItem> items, int start, int end, string digits,
        bool grouped, bool minimumDigits, bool padWithZeros = false) {
        if (minimumDigits && digits.Length == 0) digits = "0";
        int position = 0;
        for (int index = start; index < end; index++) if (items[index].Kind == TextFormatItemKind.Digit) position++;
        bool first = true;
        for (int index = start; index < end; index++) {
            if (items[index].Kind != TextFormatItemKind.Digit) { text.Append(items[index].Text); continue; }
            position--;
            // The first placeholder also takes the digits that have none of their own.
            for (int digit = first ? Math.Max(digits.Length - 1, position) : position; digit >= position; digit--) {
                char character = digit < digits.Length ? digits[digits.Length - 1 - digit]
                    : padWithZeros || items[index].Placeholder == '0' ? '0' : items[index].Placeholder == '?' ? ' ' : '\0';
                if (character == '\0') continue;
                text.Append(character);
                if (grouped && digit > 0 && digit % 3 == 0) text.Append(character == ' ' ? ' ' : ',');
            }
            first = false;
        }
    }

    private static void AppendFractionDigits(StringBuilder text, List<TextFormatItem> items, int start, int end, string digits) {
        int shown = digits.Length;
        // Trailing zeros disappear up to the last digit or required placeholder.
        for (int index = end - 1; index >= start && shown > 0; index--) {
            if (items[index].Kind != TextFormatItemKind.Digit) continue;
            if (items[index].Placeholder == '0' || digits[shown - 1] != '0') break;
            shown--;
        }
        int position = 0;
        for (int index = start; index < end; index++) {
            TextFormatItem item = items[index];
            if (item.Kind == TextFormatItemKind.Point) text.Append('.');
            else if (item.Kind != TextFormatItemKind.Digit) text.Append(item.Text);
            else {
                if (position < shown) text.Append(digits[position]);
                else if (item.Placeholder == '?') text.Append(' ');
                position++;
            }
        }
    }
}
