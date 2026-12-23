using System.Globalization;

namespace OfficeIMO.Spreadsheet {
    internal static partial class SpreadsheetNumberFormatDisplay {
        internal const char LiteralPunctuationMarker = '\u0001';

        /// <summary>Formats numeric cell text with optional culture; null preserves the caller's fallback when the value or scaled result cannot be represented.</summary>
        internal static string? FormatNumericValue(double value, string formatCode, IFormatProvider? provider = null) {
            provider ??= CultureInfo.InvariantCulture;
            if (double.IsNaN(value) || double.IsInfinity(value)) return null;
            int preferredSection = value < 0 ? 1 : value == 0 ? 2 : 0;
            string section = SelectNumberFormatSection(formatCode, preferredSection, value, out int selectedSection);
            if (section.Length == 0) {
                return string.Empty;
            }

            if (TryFindGeneralToken(section, out int generalStart)) {
                return FormatGeneralSection(value, section, generalStart, selectedSection, provider);
            }

            string normalized = StripNumberFormatDecorations(section);
            string lower = normalized.ToLowerInvariant();

            if (SpreadsheetNumberFormatSyntax.Parse(section).Tokens.Any(token => token.Kind == SpreadsheetNumberFormatTokenKind.TextPlaceholder)) {
                return value.ToString(provider);
            }

            if (!ContainsNumericPlaceholder(normalized)) {
                string literal = CleanLiteralAffix(normalized);
                return string.IsNullOrEmpty(literal) ? null : literal;
            }

            if (IsZeroValue(value) && HasOnlyOptionalDigitPlaceholders(normalized)) {
                // Optional digits show nothing for zero, but the section's literals still print, such as the
                // dash of the accounting zero section _(* "-"??_).
                return ApplyNumericAffixes(normalized, InsertInteriorLiterals(string.Empty, FindInteriorLiterals(normalized),
                    NumberFormatInfo.GetInstance(provider)), NumberFormatInfo.GetInstance(provider));
            }

            if (TryFormatFraction(value, normalized, selectedSection, out string fractionText, provider)) {
                return ApplyFractionAffixes(normalized, fractionText);
            }

            if (TryFormatScientific(value, normalized, selectedSection, out string scientificText, provider)) return scientificText;

            int percentPlaceholders = CountPercentPlaceholders(section);
            bool thousands = lower.Contains("#,##") || lower.Contains(",##");
            DecimalPlaceInfo decimalPlaces = GetDecimalPlaceInfo(lower);
            double displayValue = value;
            for (int i = 0; i < percentPlaceholders; i++) {
                displayValue *= 100D;
            }

            int scalingCommas = CountScalingCommas(normalized);
            for (int i = 0; i < scalingCommas; i++) {
                displayValue /= 1000D;
            }

            if (double.IsNaN(displayValue) || double.IsInfinity(displayValue)) return null;

            if (selectedSection == 1) {
                displayValue = Math.Abs(displayValue);
            }

            string numericFormat = thousands
                ? "N" + decimalPlaces.Maximum.ToString(CultureInfo.InvariantCulture)
                : "F" + decimalPlaces.Maximum.ToString(CultureInfo.InvariantCulture);
            double roundedValue = decimalPlaces.Maximum <= 15
                && !double.IsNaN(displayValue) && !double.IsInfinity(displayValue)
                ? RoundForDisplay(displayValue, decimalPlaces.Maximum)
                : displayValue;
            var numberFormat = NumberFormatInfo.GetInstance(provider);
            string text = roundedValue.ToString(numericFormat, numberFormat);
            if (decimalPlaces.Optional > 0) {
                text = TrimOptionalDecimalPlaces(text, decimalPlaces.Required, numberFormat);
            }
            text = PadRequiredIntegerDigits(text, GetRequiredIntegerDigits(normalized), thousands, numberFormat);

            return ApplyNumericAffixes(normalized, InsertInteriorLiterals(text, FindInteriorLiterals(normalized), numberFormat), numberFormat);
        }

    }
}
