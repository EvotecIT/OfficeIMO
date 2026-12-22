using System.Globalization;

namespace OfficeIMO.Excel {

    public partial class ExcelSheet {
        private bool TryFinancialScalar(string token, out double number, out FormulaArgumentValue error,
            bool allowBoolean = true, bool allowPercentText = false, bool leaveNumberText = false) {
            number = 0; error = default;
            if (!TryResolveFormulaArgument(token, out var value) || value.IsUnresolvedFormula) return false;
            if (value.IsError) { error = value; return true; }
            if (!allowBoolean && value.IsBoolean) { error = FormulaArgumentValue.Error("#VALUE!"); return true; }
            if (!value.HasValue) return true;
            if (value.Number.HasValue) number = value.Number.Value;
            else {
                string? text = value.Text;
                bool percent = allowPercentText && text?.TrimEnd().EndsWith("%", StringComparison.Ordinal) == true;
                if (percent) {
                    text = text!.TrimEnd();
                    text = text.Substring(0, text.Length - 1);
                }
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out number)) {
                    // Excel also reads currency, grouped, date and other number texts, whose values are not known here.
                    if (leaveNumberText && MayBeNumberText(text)) return false;
                    error = FormulaArgumentValue.Error("#VALUE!"); return true;
                }
                if (percent) number /= 100d;
            }
            if (!IsFinite(number)) error = FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private static bool MayBeNumberText(string? text) =>
            text != null && text.Any(char.IsDigit)
            && text.All(character => char.IsLetterOrDigit(character) || char.IsWhiteSpace(character) || "+-.,'/:()%".IndexOf(character) >= 0
                || char.GetUnicodeCategory(character) == UnicodeCategory.CurrencySymbol)
            && (!text.Any(char.IsLetter) || DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out _));

        private bool TryResolveFinancialSeries(string token, ref int budget, out List<FormulaArgumentValue> values) {
            if (TryResolveFormulaRange(token, out IReadOnlyList<FormulaArgumentValue> range, ref budget, out bool isReference)) {
                values = new List<FormulaArgumentValue>(range);
                return true;
            }
            values = null!;
            if (isReference) return false;
            token = token.Trim();
            values = new List<FormulaArgumentValue>();
            if (token.Length < 2 || token[0] != '{' || token[token.Length - 1] != '}') {
                if (!TryResolveFormulaArgument(token, out var scalar) || budget-- <= 0) return false;
                values.Add(scalar); return true;
            }
            return TryResolveFormulaArrayConstant(token, ref budget, out values, out _);
        }
    }
}
