using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateTextConversion(string function, IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count == 0 || tokens.Count > (function == "NUMBERVALUE" ? 3 : 1)) return false;
            // T reads the first cell of a range.
            FormulaArgumentValue value;
            if (function == "T" && MayBeRange(tokens[0])
                && TryResolveFormulaRangeReferenceWithError(tokens[0], out ExcelSheet sheet, out int top, out int left, out _, out _, out _))
                value = ResolveFormulaDependency(sheet, top, left);
            else if (!TryResolveFormulaArgument(tokens[0], out value)) return false;
            if (value.IsUnresolvedFormula) return false;
            if (function == "NUMBERVALUE") return TryEvaluateNumberValue(value, tokens, out result);
            if (value.IsError) {
                result = value;
                return true;
            }
            if (function == "UNICHAR") {
                if (!TryGetUnicodeScalarArgument(value, out double code)) {
                    result = FormulaArgumentValue.Error("#VALUE!");
                } else {
                    code = Math.Truncate(code);
                    result = code < 1 || code > 0x10FFFF ? FormulaArgumentValue.Error("#VALUE!")
                        : code >= 0xD800 && code <= 0xDFFF ? FormulaArgumentValue.Error("#N/A")
                        : new FormulaArgumentValue(null, char.ConvertFromUtf32((int)code));
                }
                return true;
            }
            if (function == "T") {
                bool isText = value.SourceCellKind == ExcelCellDataKind.Text || (!value.IsBoolean && !value.Number.HasValue);
                result = new FormulaArgumentValue(null, isText ? value.Text ?? string.Empty : string.Empty);
                return true;
            }

            string text = FormulaValueToText(value);
            if (function == "CLEAN") {
                result = new FormulaArgumentValue(null, new string(text.Where(character => character >= ' ').ToArray()));
            } else if (text.Length == 0 || (char.IsSurrogate(text[0]) && !char.IsSurrogatePair(text, 0))) {
                result = FormulaArgumentValue.Error("#VALUE!");
            } else {
                result = FormulaArgumentValue.FromNumber(char.ConvertToUtf32(text, 0));
            }
            return true;
        }

        private static bool TryGetUnicodeScalarArgument(FormulaArgumentValue value, out double code) {
            code = value.Number ?? 0;
            if (value.HasValue && !value.Number.HasValue
                && !OfficeRoundTripText.TryParse(value.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out code)) return false;
            return IsFinite(code);
        }

        private bool TryEvaluateNumberValue(FormulaArgumentValue value, IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            NumberFormatInfo culture = CultureInfo.CurrentCulture.NumberFormat;
            if (!TryResolveNumberValueSeparator(tokens, 1, culture.NumberDecimalSeparator, out string decimalText, out var decimalError)
                || !TryResolveNumberValueSeparator(tokens, 2, culture.NumberGroupSeparator, out string groupText, out var groupError)) return false;
            result = value.IsError ? value : decimalError.IsError ? decimalError : groupError;
            if (result.IsError) return true;
            if (decimalText.Length == 0 || groupText.Length == 0 || decimalText[0] == groupText[0] || value.IsBoolean) {
                result = FormulaArgumentValue.Error("#VALUE!");
            } else if (value.Number.HasValue && value.SourceCellKind != ExcelCellDataKind.Text) {
                result = FormulaArgumentValue.FromNumber(value.Number.Value);
            } else if (TryParseNumberValue(value.Text ?? string.Empty, decimalText[0], groupText[0], out double converted)) {
                result = FormulaArgumentValue.FromNumber(converted);
            } else {
                result = FormulaArgumentValue.Error("#VALUE!");
            }
            return true;
        }

        private bool TryResolveNumberValueSeparator(IReadOnlyList<string> tokens, int index, string defaultSeparator,
            out string separator, out FormulaArgumentValue error) {
            separator = defaultSeparator;
            error = default;
            if (tokens.Count <= index) return true;
            if (string.IsNullOrWhiteSpace(tokens[index])) {
                separator = string.Empty;
                return true;
            }
            if (!TryResolveFormulaArgument(tokens[index], out FormulaArgumentValue value) || value.IsUnresolvedFormula) return false;
            if (value.IsError) error = value;
            else separator = FormulaValueToText(value);
            return true;
        }

        private static bool TryParseNumberValue(string text, char decimalSeparator, char groupSeparator, out double result) {
            result = 0;
            text = text.Replace(" ", string.Empty);
            int length = text.Length;
            while (length > 0 && text[length - 1] == '%') length--;
            if (length == 0) return true;

            var normalized = new StringBuilder(length);
            bool seenDecimal = false;
            for (int i = 0; i < length; i++) {
                char character = text[i];
                if (character == decimalSeparator) {
                    if (seenDecimal) return false;
                    seenDecimal = true;
                    normalized.Append('.');
                } else if (character == groupSeparator) {
                    if (seenDecimal) return false;
                } else {
                    // A dot is only a decimal point when chosen as a separator.
                    if (character == '.') return false;
                    normalized.Append(character);
                }
            }

            // Excel truncates excess digits in text-to-number conversion. Keep
            // their positions and leave any exponent untouched.
            int significantDigits = 0;
            for (int i = 0; i < normalized.Length; i++) {
                char character = normalized[i];
                if (character is 'e' or 'E') break;
                if (character < '0' || character > '9' || (character == '0' && significantDigits == 0)) continue;
                if (++significantDigits > 15) normalized[i] = '0';
            }

            if (!OfficeRoundTripText.TryParse(normalized.ToString(), NumberStyles.Float, CultureInfo.InvariantCulture, out result)
                || !IsFinite(result)) return false;
            for (int i = length; i < text.Length && result != 0; i++) result /= 100d;
            return true;
        }
    }
}
