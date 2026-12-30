using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private static readonly Regex FormatCondition = new(@"^(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)$", RegexOptions.CultureInvariant);
    private static readonly Regex FractionFormat = new(@"^(?:(?<integer>#|0)(?: |\\ |"" ""))?(?<numerator>[?#]+|0)/(?<denominator>[?#]{1,9}|0|[1-9]\d{0,8})(?![\d?#])", RegexOptions.CultureInvariant);
    private static readonly Regex ScientificFormat = new(@"^(?<integer>#*0+)(?:\.(?<required>0*)(?<optional>#*))?[Ee](?<sign>[+-])(?<exponent>0+)(?![\d?#])", RegexOptions.CultureInvariant);
    // Seven commas divide the largest numbers that are not scientific anyway to nothing.
    private const int MaxThousandsDivisors = 7;
    private static readonly Dictionary<string, string> FormatColors = new(StringComparer.OrdinalIgnoreCase) {
        ["Black"] = "#000000", ["Blue"] = "#0000ff", ["Cyan"] = "#00ffff", ["Green"] = "#00ff00",
        ["Magenta"] = "#ff00ff", ["Red"] = "#ff0000", ["White"] = "#ffffff", ["Yellow"] = "#ffff00"
    };

    /// <summary>
    /// Writes a format for numbers as an ODF data style. The style holds the last part of the format and names a further style for
    /// each of the others, with the values it applies to. Returns null when ODF has no counterpart for a part.
    /// </summary>
    /// <param name="name">The name of the style that cells use.</param>
    /// <param name="format">The Excel format.</param>
    /// <param name="exact">Whether numbers look the same, apart from the width of the spaces that align them.</param>
    private static IReadOnlyList<XElement>? CreateNumberStyles(string name, SpreadsheetNumberFormatSyntax format, out bool exact) {
        exact = true;
        if (!format.IsValid) return null;
        var sections = new List<List<SpreadsheetNumberFormatToken>> { new() };
        foreach (SpreadsheetNumberFormatToken token in format.Tokens) {
            if (token.Kind == SpreadsheetNumberFormatTokenKind.SectionSeparator) sections.Add(new());
            else sections[sections.Count - 1].Add(token);
        }
        if (sections.Count > 4) return null;

        List<SpreadsheetNumberFormatToken>? text = null;
        if (sections.Count == 4 || sections.Count > 1 && sections[sections.Count - 1].Any(static token => token.Kind == SpreadsheetNumberFormatTokenKind.TextPlaceholder)) {
            text = sections[sections.Count - 1];
            sections.RemoveAt(sections.Count - 1);
        }
        bool plainText = text is { Count: 1 } && text[0].Kind == SpreadsheetNumberFormatTokenKind.TextPlaceholder;
        Match?[] conditions = sections.Select(static section => section.Where(static token => token.Kind == SpreadsheetNumberFormatTokenKind.BracketedDirective)
            .Select(static token => FormatCondition.Match(token.Value)).FirstOrDefault(static match => match.Success)).ToArray();
        bool conditional = conditions.Any(static match => match != null);
        // Excel applies the last part to all values that are left. It mixes other formats with its usual parts in ways ODF can't state.
        if (conditional && (sections.Count == 1 || conditions[conditions.Length - 1] != null || conditions.Take(conditions.Length - 1).Contains(null))) return null;
        // Text looks the same without a part that only shows it as it is.
        if (text != null && plainText && (conditional || sections.Count < 3)) text = null;
        if (text != null && (conditional || sections.Count == 1)) return null;

        var styles = new List<XElement>();
        for (int index = 0; index < sections.Count; index++) {
            XElement? style = CreateSectionStyle(sections[index], isZero: !conditional && index == 2, ref exact);
            if (style == null || sections.Count == 1 && !style.Elements().Any(static child => child.Name.LocalName is "number" or "scientific-number" or "fraction")) return null;
            styles.Add(style);
        }

        XElement main;
        string[] applies;
        if (text != null) {
            if (CreateTextStyle(text) is not { } textStyle) return null;
            main = textStyle;
            if (styles.Count == 2) styles.Add(new XElement(styles[0]));
            applies = new[] { ">0", "<0", "=0" };
        } else {
            main = styles[styles.Count - 1];
            styles.RemoveAt(styles.Count - 1);
            applies = conditional ? conditions.Take(styles.Count).Select(static match => (match!.Groups[1].Value == "<>" ? "!=" : match.Groups[1].Value) + match.Groups[2].Value).ToArray()
                : styles.Count == 1 ? new[] { ">=0" } : new[] { ">0", "<0" };
        }
        main.SetAttributeValue(OdfNamespaces.Style + "name", name);
        for (int index = 0; index < styles.Count; index++) {
            string applied = name + "P" + index.ToString(CultureInfo.InvariantCulture);
            styles[index].SetAttributeValue(OdfNamespaces.Style + "name", applied);
            styles[index].SetAttributeValue(OdfNamespaces.Style + "volatile", "true");
            main.Add(new XElement(OdfNamespaces.Style + "map", new XAttribute(OdfNamespaces.Style + "condition", "value()" + applies[index]),
                new XAttribute(OdfNamespaces.Style + "apply-style-name", applied)));
        }
        styles.Add(main);
        return styles;
    }

    private static XElement? CreateTextStyle(List<SpreadsheetNumberFormatToken> tokens) {
        var content = new SectionContent(OdfNamespaces.Number + "text-style");
        foreach (SpreadsheetNumberFormatToken token in tokens) {
            if (token.Kind == SpreadsheetNumberFormatTokenKind.TextPlaceholder) content.Add(new XElement(OdfNamespaces.Number + "text-content"));
            else if (!content.TryAddDecoration(token)) return null;
        }
        return content.ToStyle();
    }

    private static XElement? CreateSectionStyle(List<SpreadsheetNumberFormatToken> tokens, bool isZero, ref bool exact) {
        bool percentage = tokens.Any(static token => token.Kind == SpreadsheetNumberFormatTokenKind.Percent);
        bool currency = !percentage && tokens.Any(static token => token.Kind == SpreadsheetNumberFormatTokenKind.Currency && token.Value.Length > 0);
        // The digits of zero are blank when all of them are optional, but question marks keep their width.
        bool blankZero = isZero && !tokens.Any(IsFractionSlash) && tokens.Where(static token => token.Kind is SpreadsheetNumberFormatTokenKind.Placeholder or SpreadsheetNumberFormatTokenKind.DecimalSeparator)
            .All(static token => token.Text[0] == '?');
        var content = new SectionContent(OdfNamespaces.Number + (percentage ? "percentage-style" : currency ? "currency-style" : "number-style"));
        bool wroteNumber = false, wrotePercent = false;
        for (int index = 0; index < tokens.Count; index++) {
            SpreadsheetNumberFormatToken token = tokens[index];
            if (token.Kind == SpreadsheetNumberFormatTokenKind.Percent) {
                if (wrotePercent) return null;
                wrotePercent = true;
                content.Words.Append('%');
            } else if (token.Kind == SpreadsheetNumberFormatTokenKind.Currency) {
                if (token.Value.Length == 0) {
                    exact &= string.IsNullOrEmpty(token.LocaleCode);
                } else if (currency) {
                    content.Add(CreateCurrencySymbol(token));
                    // A style has one currency symbol; any other is text.
                    currency = false;
                } else {
                    content.Words.Append(token.Value);
                }
            } else if (blankZero && token.Kind == SpreadsheetNumberFormatTokenKind.Placeholder) {
                content.Words.Append(' ', token.Text.Length);
            } else if (token.Kind is SpreadsheetNumberFormatTokenKind.Placeholder or SpreadsheetNumberFormatTokenKind.DecimalSeparator || IsGeneral(tokens, index)) {
                bool fixedDecimals = content.Name.LocalName != "number-style";
                if (wroteNumber || CreateNumber(tokens, fixedDecimals, ref index, ref exact) is not { } number) return null;
                wroteNumber = true;
                content.Add(number);
            } else if (token.Kind == SpreadsheetNumberFormatTokenKind.ScalingSeparator) {
                // The number holds how often it is divided, wherever in the section the commas stand.
                continue;
            } else if (percentage && token.Kind == SpreadsheetNumberFormatTokenKind.Literal && token.Value.Contains('%')
                || !content.TryAddDecoration(token)) {
                return null;
            }
        }
        // Commas without digits have nothing to divide.
        return !wroteNumber && !blankZero && tokens.Any(static token => token.Kind == SpreadsheetNumberFormatTokenKind.ScalingSeparator) ? null : content.ToStyle();
    }

    private static bool IsGeneral(List<SpreadsheetNumberFormatToken> tokens, int index) =>
        string.Equals(string.Concat(tokens.Skip(index).Take("General".Length).Select(static token => token.Text)), "General", StringComparison.OrdinalIgnoreCase);

    private static XElement CreateCurrencySymbol(SpreadsheetNumberFormatToken token) {
        var symbol = new XElement(OdfNamespaces.Number + "currency-symbol", token.Value);
        CultureInfo? culture = null;
        if (!string.IsNullOrEmpty(token.LocaleCode) && TryReadFormatCulture(token.LocaleCode!, ref culture) && culture != null) {
            WriteLanguage(symbol, culture);
        }
        return symbol;
    }

    /// <summary>Writes the digits that start at a token, and moves to the last token that belongs to them.</summary>
    private static XElement? CreateNumber(List<SpreadsheetNumberFormatToken> tokens, bool fixedDecimals, ref int index, ref bool exact) {
        static XAttribute Attribute(string name, object value) => new(OdfNamespaces.Number + name, value);
        int thousands = tokens.Count(static token => token.Kind == SpreadsheetNumberFormatTokenKind.ScalingSeparator);
        if (thousands > MaxThousandsDivisors) return null;
        if (IsGeneral(tokens, index)) {
            if (fixedDecimals || thousands > 0) return null;
            index += "General".Length - 1;
            return new XElement(OdfNamespaces.Number + "number", Attribute("min-integer-digits", 1));
        }

        string rest = string.Concat(tokens.Skip(index).Select(static token => token.Text));
        if (FractionFormat.Match(rest) is { Success: true } fraction) {
            // ODF has no fractions or exponents in styles for currencies and percentages.
            if (fixedDecimals || thousands > 0) return null;
            index = Skip(tokens, index, fraction.Length);
            string denominator = fraction.Groups["denominator"].Value;
            bool fixedDenominator = denominator[0] is >= '1' and <= '9';
            // ODF can't state that a whole number still shows its fraction, as in 5 0/1.
            exact &= fraction.Groups["numerator"].Value != "0" && denominator != "0";
            return new XElement(OdfNamespaces.Number + "fraction",
                fraction.Groups["integer"].Success ? Attribute("min-integer-digits", fraction.Groups["integer"].Value == "0" ? 1 : 0) : null,
                Attribute("min-numerator-digits", fraction.Groups["numerator"].Length),
                fixedDenominator ? Attribute("denominator-value", denominator) : Attribute("min-denominator-digits", denominator.Length),
                // Without a limit, an application may choose a closer fraction with more digits.
                fixedDenominator ? null : Attribute("max-denominator-value", new string('9', denominator.Length)));
        }
        if (ScientificFormat.Match(rest) is { Success: true } scientific) {
            if (fixedDecimals || thousands > 0) return null;
            // ODF always shows a capital E.
            exact &= !scientific.Value.Contains('e');
            index = Skip(tokens, index, scientific.Length);
            string integer = scientific.Groups["integer"].Value;
            int decimals = scientific.Groups["required"].Length, optional = scientific.Groups["optional"].Length;
            return new XElement(OdfNamespaces.Number + "scientific-number",
                Attribute("decimal-places", decimals + optional), optional > 0 ? Attribute("min-decimal-places", decimals) : null,
                Attribute("min-integer-digits", integer.Count(static digit => digit == '0')),
                Attribute("min-exponent-digits", scientific.Groups["exponent"].Length),
                Attribute("exponent-interval", integer.Length),
                Attribute("forced-exponent-sign", scientific.Groups["sign"].Value == "+"));
        }

        // The last digit or separator of the number. Text between the digits before the decimal separator belongs to it.
        int point = tokens.FindIndex(index, static token => token.Kind == SpreadsheetNumberFormatTokenKind.DecimalSeparator);
        int lastInteger = tokens.FindLastIndex(point < 0 ? tokens.Count - 1 : point, static token => token.Kind == SpreadsheetNumberFormatTokenKind.Placeholder);
        var digits = new StringBuilder();
        var embedded = new List<(int After, string Text)>();
        bool grouping = false;
        int position = index;
        for (; position <= lastInteger; position++) {
            SpreadsheetNumberFormatToken token = tokens[position];
            if (token.Kind == SpreadsheetNumberFormatTokenKind.Placeholder) digits.Append(token.Text);
            else if (token.Kind == SpreadsheetNumberFormatTokenKind.GroupSeparator) grouping = true;
            else if (!IsFractionSlash(token) && IsWord(token, out string word)) embedded.Add((digits.Length, word));
            else return null;
        }
        string decimalDigits = string.Empty;
        if (point >= 0) {
            while (position < point && tokens[position].Kind == SpreadsheetNumberFormatTokenKind.ScalingSeparator) position++;
            if (position != point) return null;
            position++;
            while (position < tokens.Count && tokens[position].Kind == SpreadsheetNumberFormatTokenKind.Placeholder) decimalDigits += tokens[position++].Text;
            if (decimalDigits.Length == 0) return null;
        }
        index = position - 1;
        string integerDigits = digits.ToString();
        // ODF states the blanks in place of missing decimals for whole numbers, and LibreOffice reads them for every number. Only
        // LibreOffice has blanks before the decimal separator, as part of the digits that others fill with zeros.
        string shownDigits = integerDigits.TrimStart('#');
        int blanks = shownDigits.Length - shownDigits.TrimStart('?').Length;
        if (blanks > 0) exact = false;
        int required = decimalDigits.TrimEnd('#', '?').Length;
        string optionalDecimals = decimalDigits.Substring(required);
        bool blankDecimals = optionalDecimals.Length > 0 && optionalDecimals.Trim('?').Length == 0;
        // Whole numbers show the blank in place of all decimals, also of those that Excel always shows.
        if ((!blankDecimals || required > 0) && optionalDecimals.Contains('?')) exact = false;
        if (shownDigits.Substring(blanks).Trim('0').Length > 0 || decimalDigits.Substring(0, required).Trim('0').Length > 0) return null;
        return new XElement(OdfNamespaces.Number + "number",
            Attribute("decimal-places", decimalDigits.Length), required < decimalDigits.Length ? Attribute("min-decimal-places", required) : null,
            blankDecimals ? Attribute("decimal-replacement", " ") : null,
            Attribute("grouping", grouping), Attribute("min-integer-digits", shownDigits.Length),
            blanks > 0 ? new XAttribute(XNamespace.Xmlns + "loext", OdfNamespaces.LoExt.NamespaceName) : null,
            blanks > 0 ? new XAttribute(OdfNamespaces.LoExt + "max-blank-integer-digits", blanks) : null,
            thousands > 0 ? Attribute("display-factor", "1" + new string('0', 3 * thousands)) : null,
            // Their place is counted from the decimal separator.
            embedded.GroupBy(static item => item.After).Select(group => new XElement(OdfNamespaces.Number + "embedded-text",
                Attribute("position", integerDigits.Length - group.Key), string.Concat(group.Select(static item => item.Text)))));
    }

    private static bool IsFractionSlash(SpreadsheetNumberFormatToken token) => token.Kind != SpreadsheetNumberFormatTokenKind.Literal && token.Text == "/";

    private static int Skip(List<SpreadsheetNumberFormatToken> tokens, int index, int length) {
        int end = tokens[index].Position + length;
        while (index + 1 < tokens.Count && tokens[index + 1].Position < end) index++;
        return index;
    }

    /// <summary>Reads text of a format: quoted, escaped, the space that takes the width of a character, or a sign that needs no quotes.</summary>
    private static bool IsWord(SpreadsheetNumberFormatToken token, out string word) {
        word = token.Text[0] == '_' ? " " : token.Value;
        return token.Kind == SpreadsheetNumberFormatTokenKind.Literal ? token.Text[0] != '*'
            : token.Kind == SpreadsheetNumberFormatTokenKind.Other && !char.IsLetterOrDigit(token.Text[0]);
    }

    private static void WriteLanguage(XElement element, CultureInfo culture) {
        string[] tag = culture.Name.Split('-');
        element.SetAttributeValue(OdfNamespaces.Number + "language", tag[0]);
        if (tag.Length > 2) element.SetAttributeValue(OdfNamespaces.Number + "script", tag[1]);
        if (tag.Length > 1) element.SetAttributeValue(OdfNamespaces.Number + "country", tag[tag.Length - 1]);
    }

    /// <summary>Collects the parts of one data style in their order.</summary>
    private sealed class SectionContent {
        private readonly List<XElement> _parts = new();
        private XElement? _color;
        private bool _filled;

        internal SectionContent(XName name) { Name = name; }

        internal XName Name { get; }

        /// <summary>Text that is not written yet.</summary>
        internal StringBuilder Words { get; } = new();

        internal void Add(XElement part) {
            FlushWords();
            _parts.Add(part);
        }

        /// <summary>Adds text, a repeated character or a color. A condition is written elsewhere.</summary>
        internal bool TryAddDecoration(SpreadsheetNumberFormatToken token) {
            if (token.Kind == SpreadsheetNumberFormatTokenKind.BracketedDirective) {
                if (FormatCondition.IsMatch(token.Value)) return true;
                if (_color != null || !FormatColors.TryGetValue(token.Value, out string? color)) return false;
                _color = new XElement(OdfNamespaces.Style + "text-properties", new XAttribute(OdfNamespaces.Fo + "color", color));
                return true;
            }
            if (token.Kind == SpreadsheetNumberFormatTokenKind.Literal && token.Text[0] == '*') {
                if (_filled || token.Value.Length == 0) return false;
                _filled = true;
                Add(new XElement(OdfNamespaces.Number + "fill-character", token.Value));
                return true;
            }
            if (!IsWord(token, out string word)) return false;
            Words.Append(word);
            return true;
        }

        internal XElement ToStyle() {
            FlushWords();
            // A part of the format that shows nothing.
            if (_parts.Count == 0) _parts.Add(new XElement(OdfNamespaces.Number + "text"));
            return new XElement(Name, _color, _parts);
        }

        private void FlushWords() {
            if (Words.Length == 0) return;
            _parts.Add(new XElement(OdfNamespaces.Number + "text", Words.ToString()));
            Words.Clear();
        }
    }
}
