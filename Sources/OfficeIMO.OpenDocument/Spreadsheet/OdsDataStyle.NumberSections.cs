using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.OpenDocument;

public sealed partial class OdsDataStyle {
    private static readonly Regex MapCondition = new Regex(
        @"^\s*value\(\)\s*(<=|>=|!=|<|>|=)\s*(-?\d+(?:\.\d+)?)\s*$", RegexOptions.CultureInvariant);

    // The ASCII, Arabic, small and full-width signs. Excel only knows the first one.
    private static readonly char[] PercentSigns = { '%', '\u066A', '\uFE6A', '\uFF05' };

    private static readonly Dictionary<string, string> ExcelColors = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) {
        ["#000000"] = "[Black]", ["#0000ff"] = "[Blue]", ["#00ffff"] = "[Cyan]", ["#00ff00"] = "[Green]",
        ["#ff00ff"] = "[Magenta]", ["#ff0000"] = "[Red]", ["#ffffff"] = "[White]", ["#ffff00"] = "[Yellow]"
    };

    /// <summary>Writes a style and the styles it applies under conditions as the sections of one Excel format.</summary>
    private static bool TryBuildSections(XElement style, OdfStyleRepository styles, out string formatCode, ref bool approximated) {
        formatCode = string.Empty;
        XElement[] maps = style.Elements(OdfNamespaces.Style + "map").ToArray();
        if (!TryBuildSection(style, allowNoNumber: maps.Length > 0, out string otherwise, ref approximated)) return false;
        if (maps.Length == 0) {
            formatCode = otherwise;
            return true;
        }
        bool isText = style.Name == OdfNamespaces.Number + "text-style";
        // Excel has two conditions and a remainder; a text style adds the section for text.
        if (maps.Length > (isText ? 3 : 2)) return false;
        var sections = new List<(string Operator, string Operand, string Code)>();
        foreach (XElement map in maps) {
            Match match = MapCondition.Match((string?)map.Attribute(OdfNamespaces.Style + "condition") ?? string.Empty);
            string? name = (string?)map.Attribute(OdfNamespaces.Style + "apply-style-name");
            XElement? applied = name == null || style.Parent == null ? null : styles.FindDataStyle(style.Parent, name) ?? styles.FindCommonDataStyleElement(name);
            if (!match.Success || applied == null || applied.Elements(OdfNamespaces.Style + "map").Any()
                || !TryBuildSection(applied, allowNoNumber: true, out string code, ref approximated)) return false;
            sections.Add((match.Groups[1].Value, match.Groups[2].Value, code));
        }
        string conditions = string.Join(" ", sections.Select(static section => section.Operator + section.Operand));
        if (isText) {
            if (conditions != ">0 <0 =0" && conditions != ">0 <0") return false;
            if (sections.Count == 2) sections.Add(("=", "0", "General"));
            formatCode = string.Join(";", sections.Select(static section => section.Code)) + ";" + otherwise;
        } else if (conditions is ">=0" or ">0 <0") {
            formatCode = string.Join(";", sections.Select(static section => section.Code)) + ";" + otherwise;
        } else {
            formatCode = string.Concat(sections.Select(static section =>
                "[" + (section.Operator == "!=" ? "<>" : section.Operator) + section.Operand + "]" + section.Code + ";")) + otherwise;
        }
        return formatCode.Length <= MaxExcelNumberFormatCodeLength;
    }

    private static bool TryBuildSection(XElement style, bool allowNoNumber, out string code, ref bool approximated) {
        code = string.Empty;
        bool isPercentage = style.Name == OdfNamespaces.Number + "percentage-style";
        bool isText = style.Name == OdfNamespaces.Number + "text-style";
        if (!isPercentage && !isText && style.Name != OdfNamespaces.Number + "number-style"
            && style.Name != OdfNamespaces.Number + "currency-style") return false;
        var builder = new StringBuilder();
        bool wroteNumber = false, wrotePercent = false;
        int numberEnd = 0;
        foreach (XElement child in style.Elements()) {
            if (child.Name == OdfNamespaces.Style + "map") continue;
            if (child.Name == OdfNamespaces.Style + "text-properties") {
                string? color = (string?)child.Attribute(OdfNamespaces.Fo + "color");
                if (color == null) continue;
                if (!ExcelColors.TryGetValue(color, out string? excelColor) || excelColor.Length > MaxExcelNumberFormatCodeLength - builder.Length) return false;
                builder.Insert(0, excelColor);
                numberEnd += excelColor.Length;
            } else if (child.Name == OdfNamespaces.Number + "currency-symbol"
                || child.Name == OdfNamespaces.Number + "text" || child.Name == OdfNamespaces.LoExt + "text") {
                string text = child.Value;
                int percent = isPercentage && !wrotePercent ? text.IndexOfAny(PercentSigns) : -1;
                if (percent < 0) {
                    if (!TryAppendExcelLiteral(builder, text)) return false;
                } else {
                    if (!TryAppendExcelLiteral(builder, text.Substring(0, percent)) || !TryAppend(builder, "%")
                        || !TryAppendExcelLiteral(builder, text.Substring(percent + 1))) return false;
                    wrotePercent = true;
                    // Excel knows one percent sign only.
                    approximated |= text[percent] != '%';
                }
            } else if (child.Name == OdfNamespaces.Number + "fill-character" || child.Name == OdfNamespaces.LoExt + "fill-character") {
                if (child.Value.Length != 1 || !TryAppend(builder, "*" + child.Value)) return false;
            } else if (isText && child.Name == OdfNamespaces.Number + "text-content") {
                if (!TryAppend(builder, "@")) return false;
            } else if (!isText && !wroteNumber && TryBuildNumber(child, isPercentage || style.Name == OdfNamespaces.Number + "currency-style", ref approximated, out string number)) {
                if (!TryAppend(builder, number)) return false;
                wroteNumber = true;
                numberEnd = builder.Length;
            } else return false;
        }
        if (!wroteNumber && !isText && !allowNoNumber) return false;
        // Excel shows the value as a percentage only with a sign, and without it 25 percent would read 0.25.
        if (isPercentage && wroteNumber && !wrotePercent) {
            if (builder.Length >= MaxExcelNumberFormatCodeLength) return false;
            builder.Insert(numberEnd, '%');
            approximated = true;
        }
        code = builder.ToString();
        return true;
    }

    /// <summary>Puts text between the digits of the integer part, counted from the decimal point.</summary>
    private static bool TryEmbedText(XElement component, ref string integerPart) {
        var texts = new List<(int Position, string Text)>();
        foreach (XElement embedded in component.Elements()) {
            if (!TryReadNonNegativeInteger(embedded, "position", 0, out int position)) return false;
            texts.Add((position, embedded.Value));
        }
        // More digits than the style requires can stand on both sides of the text, as in a telephone number. Without a digit
        // before it, the text would stand in front of the whole number.
        int present = integerPart.Count(static character => character is '0' or '#' or '?'), furthest = texts.Count == 0 ? 0 : texts.Max(static item => item.Position);
        if (texts.Count > 0 && present <= furthest && furthest < MaxExcelNumberFormatCodeLength) integerPart = new string('#', furthest + 1 - present) + integerPart;
        // Inserting from the left keeps the later positions, which count from the right.
        foreach ((int position, string text) in texts.OrderByDescending(static item => item.Position)) {
            int index = integerPart.Length, digits = 0;
            while (index > 0 && digits < position) if (integerPart[--index] is '0' or '#' or '?') digits++;
            var literal = new StringBuilder();
            if (digits < position || !TryAppendExcelLiteral(literal, text) || literal.Length > MaxExcelNumberFormatCodeLength - integerPart.Length) return false;
            string tail = integerPart.Substring(index);
            integerPart = integerPart.Substring(0, index) + literal + tail;
        }
        return true;
    }

    /// <summary>Reads how many times a number is divided by a thousand before it is shown. Excel has no other divisor.</summary>
    private static bool TryReadThousands(XElement component, out int thousands) {
        thousands = 0;
        if (component.Attribute(OdfNamespaces.Number + "display-factor") is not { } attribute) return true;
        if (!double.TryParse(attribute.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double factor)) return false;
        while (factor >= 1000 && thousands < MaxExcelNumberFormatCodeLength) {
            factor /= 1000;
            thousands++;
        }
        return factor == 1;
    }

    private static bool TryBuildNumber(XElement component, bool hasFixedDecimals, ref bool approximated, out string number) {
        number = string.Empty;
        bool OnlyHas(params string[] names) => component.Elements().All(child =>
                component.Name == OdfNamespaces.Number + "number" && child.Name == OdfNamespaces.Number + "embedded-text") && component.Attributes().All(attribute =>
            attribute.IsNamespaceDeclaration || names.Contains(attribute.Name.LocalName));
        if (!TryReadNonNegativeInteger(component, "min-integer-digits", 1, out int integers)
            || !TryReadNonNegativeInteger(component, "decimal-places", 0, out int decimals)
            || integers > MaxExcelNumberFormatCodeLength || decimals > MaxExcelNumberFormatCodeLength) return false;
        bool grouping = OdfBoolean.ReadCompatible((string?)component.Attribute(OdfNamespaces.Number + "grouping"), fallback: false);
        XAttribute? minimum = component.Attribute(OdfNamespaces.Number + "min-decimal-places")
            ?? component.Attribute(OdfNamespaces.LoExt + "min-decimal-places");
        int required = decimals;
        if (minimum != null && !int.TryParse(minimum.Value, NumberStyles.None, CultureInfo.InvariantCulture, out required)) return false;
        required = Math.Min(required, decimals);
        string decimalPart = decimals == 0 ? string.Empty : "." + new string('0', required) + new string('#', decimals - required);
        string integerPart = (integers == 0 ? (grouping ? "#,###" : "#") : (grouping ? "#,##" : string.Empty)) + new string('0', integers);
        if (component.Name == OdfNamespaces.Number + "number") {
            if (!OnlyHas("min-integer-digits", "decimal-places", "min-decimal-places", "grouping", "decimal-replacement", "max-blank-integer-digits", "display-factor")
                || !TryReadThousands(component, out int thousands)) return false;
            string? replacement = (string?)component.Attribute(OdfNamespaces.Number + "decimal-replacement");
            // Excel only leaves out decimals or puts blanks in their place.
            if (replacement != null && (replacement != " " || minimum == null)) return false;
            if (replacement != null) {
                decimalPart = decimalPart.Replace('#', '?');
                // ODF shows the blank for whole numbers in place of all decimals. Excel keeps the required ones.
                approximated |= required > 0;
            }
            if (component.Attribute(OdfNamespaces.LoExt + "max-blank-integer-digits") is { } blank) {
                if (!int.TryParse(blank.Value, NumberStyles.None, CultureInfo.InvariantCulture, out int blanks)) return false;
                if (blanks > MaxExcelNumberFormatCodeLength) return false;
                // LibreOffice widens the number to its blanks.
                int width = Math.Max(integers, blanks);
                if (blanks > 0) integerPart = (grouping ? "#," + (width < 3 ? new string('#', 3 - width) : string.Empty) : string.Empty) + new string('?', blanks) + new string('0', width - blanks);
            }
            if (component.HasElements && !TryEmbedText(component, ref integerPart)) return false;
            // Without a number of decimal places, the application shows as many as the value has.
            if (!hasFixedDecimals && !grouping && !component.HasElements && integers == 1 && component.Attribute(OdfNamespaces.Number + "decimal-places") == null) {
                // Excel can't divide a number that shows as many decimals as it has.
                number = "General";
                return thousands == 0;
            }
            number = integerPart + decimalPart + new string(',', thousands);
        } else if (component.Name == OdfNamespaces.Number + "scientific-number") {
            if (!OnlyHas("min-integer-digits", "decimal-places", "min-decimal-places", "grouping", "min-exponent-digits", "forced-exponent-sign", "exponent-interval")
                || component.Attribute(OdfNamespaces.Number + "min-exponent-digits") == null
                || !TryReadNonNegativeInteger(component, "min-exponent-digits", 1, out int exponents) || exponents > MaxExcelNumberFormatCodeLength
                || !TryReadNonNegativeInteger(component, "exponent-interval", Math.Max(1, integers), out int interval)
                // ODF 1.2 cannot state the interval. LibreOffice then takes the number of integer digits, as Excel does.
                || interval < Math.Max(1, integers) || interval > MaxExcelNumberFormatCodeLength || interval > Math.Max(1, integers) && (grouping || integers == 0)) return false;
            if (interval > Math.Max(1, integers)) integerPart = new string('#', interval - integers) + integerPart;
            bool sign = OdfBoolean.ReadCompatible((string?)component.Attribute(OdfNamespaces.Number + "forced-exponent-sign"), fallback: true);
            number = integerPart + decimalPart + (sign ? "E+" : "E-") + new string('0', Math.Max(1, exponents));
        } else if (component.Name == OdfNamespaces.Number + "fraction") {
            if (!OnlyHas("min-integer-digits", "grouping", "min-numerator-digits", "min-denominator-digits", "denominator-value", "max-denominator-value")
                || component.Attribute(OdfNamespaces.Number + "min-numerator-digits") == null
                || !TryReadNonNegativeInteger(component, "min-numerator-digits", 1, out int numerator) || numerator > MaxExcelNumberFormatCodeLength
                || !TryReadNonNegativeInteger(component, "min-denominator-digits", 1, out int denominator) || denominator > MaxExcelNumberFormatCodeLength
                || !TryReadNonNegativeInteger(component, "denominator-value", 0, out int fixedDenominator)
                || !TryReadNonNegativeInteger(component, "max-denominator-value", 0, out int maximum)) return false;
            // Excel only limits the number of digits of a denominator.
            if (fixedDenominator == 0 && maximum > 0) {
                string digits = maximum.ToString(CultureInfo.InvariantCulture);
                if (digits.Trim('9').Length > 0 || denominator > digits.Length) return false;
                denominator = digits.Length;
            }
            number = (component.Attribute(OdfNamespaces.Number + "min-integer-digits") == null ? string.Empty : integerPart + " ")
                + new string('?', Math.Max(1, numerator)) + "/"
                + (fixedDenominator > 0 ? fixedDenominator.ToString(CultureInfo.InvariantCulture) : new string('?', Math.Max(1, denominator)));
        } else return false;
        return number.Length <= MaxExcelNumberFormatCodeLength;
    }
}
