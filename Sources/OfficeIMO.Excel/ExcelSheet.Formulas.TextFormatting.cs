using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsTextFormattingFunction(string function) => function is "FIXED" or "DOLLAR" or "USDOLLAR" or "BAHTTEXT"
            or "VALUETOTEXT" or "ARRAYTOTEXT" or "ASC" or "DBCS" or "JIS"
            or "LENB" or "LEFTB" or "RIGHTB" or "MIDB" or "FINDB" or "SEARCHB" or "REPLACEB";

        private bool TryEvaluateTextFormatting(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            // The byte functions count one byte per character outside double-byte system languages.
            if (function is "LENB" or "LEFTB" or "RIGHTB" or "MIDB" or "FINDB" or "SEARCHB" or "REPLACEB")
                return TryEvaluateFormulaValueCore(function.Substring(0, function.Length - 1) + "(" + arguments + ")", out result);
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count == 0) return false;
            if (function is "ASC" or "DBCS" or "JIS") {
                // Width conversion applies only under double-byte system languages; other systems return the text unchanged.
                if (tokens.Count != 1 || !TryResolveFormulaArgument(tokens[0], out FormulaArgumentValue value) || value.IsUnresolvedFormula) return false;
                result = value.IsError ? value : new FormulaArgumentValue(null, FormulaValueToText(value));
                return true;
            }
            if (function == "VALUETOTEXT") return TryEvaluateValueToText(tokens, out result);
            if (function == "ARRAYTOTEXT") return TryEvaluateArrayToText(tokens, out result);
            if (function == "BAHTTEXT") {
                if (tokens.Count != 1) return false;
                if (!TryFinancialScalar(tokens[0], out double baht, out result, allowBoolean: false)) return false;
                if (result.IsError) return true;
                result = new FormulaArgumentValue(null, FormatBahtText(baht));
                return true;
            }

            bool dollar = function is "DOLLAR" or "USDOLLAR";
            if (tokens.Count > (dollar ? 2 : 3)) return false;
            if (!TryFinancialScalar(tokens[0], out double number, out result, allowBoolean: dollar, leaveNumberText: true)) return false;
            if (result.IsError) return true;
            double decimals = 2;
            if (tokens.Count > 1 && !string.IsNullOrWhiteSpace(tokens[1])) {
                if (!TryFinancialScalar(tokens[1], out decimals, out result, allowBoolean: false)) return false;
                if (result.IsError) return true;
            }
            bool noCommas = false;
            if (tokens.Count > 2 && !string.IsNullOrWhiteSpace(tokens[2])) {
                if (!TryResolveFormulaArgument(tokens[2], out FormulaArgumentValue commas) || commas.IsUnresolvedFormula) return false;
                if (commas.IsError) { result = commas; return true; }
                if (commas.Number.HasValue) noCommas = commas.Number.Value != 0;
                else if (commas.HasValue && !bool.TryParse(commas.Text, out noCommas)) { result = FormulaArgumentValue.Error("#VALUE!"); return true; }
            }
            decimals = Math.Truncate(decimals);
            if (decimals > 127) { result = FormulaArgumentValue.Error("#VALUE!"); return true; }
            // Rounding a number this large that far can pass the largest number.
            if (decimals < -300 && Math.Abs(number) >= 1E299) return false;
            string text = FormatFixedNumber(Math.Abs(number), (int)Math.Max(decimals, -308), !noCommas, out bool isZero);
            bool negative = number < 0 && !isZero;
            if (dollar) text = negative ? "($" + text + ")" : "$" + text;
            else if (negative) text = "-" + text;
            result = new FormulaArgumentValue(null, text);
            return true;
        }

        /// <summary>Formats a non-negative number rounded to <paramref name="decimals"/> places with invariant separators.</summary>
        private static string FormatFixedNumber(double value, int decimals, bool group, out bool isZero) {
            if (decimals <= 28) value = decimals < -308 ? 0 : RoundAtDigits(value, Math.Max(decimals, -300), MidpointRounding.AwayFromZero);
            isZero = value == 0;
            // Fifteen significant digits, then zeros: the worksheet's number precision.
            string scientific = value.ToString("E14", CultureInfo.InvariantCulture);
            int exponentIndex = scientific.IndexOf('E');
            string significand = scientific.Substring(0, exponentIndex).Replace(".", string.Empty);
            int exponent = int.Parse(scientific.Substring(exponentIndex + 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
            int pointPosition = isZero ? 1 : exponent + 1;
            if (isZero) significand = "0";
            var integer = new StringBuilder();
            var fraction = new StringBuilder();
            if (pointPosition <= 0) {
                integer.Append('0');
                fraction.Append('0', Math.Min(-pointPosition, Math.Max(decimals, 0)));
                fraction.Append(significand);
            } else if (pointPosition >= significand.Length) {
                integer.Append(significand).Append('0', pointPosition - significand.Length);
            } else {
                integer.Append(significand, 0, pointPosition);
                fraction.Append(significand, pointPosition, significand.Length - pointPosition);
            }
            int places = Math.Max(decimals, 0);
            if (fraction.Length > places) fraction.Length = places;
            else fraction.Append('0', places - fraction.Length);
            string whole = integer.ToString();
            if (group && whole.Length > 3) {
                var grouped = new StringBuilder(whole.Length + whole.Length / 3);
                for (int index = 0; index < whole.Length; index++) {
                    if (index > 0 && (whole.Length - index) % 3 == 0) grouped.Append(',');
                    grouped.Append(whole[index]);
                }
                whole = grouped.ToString();
            }
            return places == 0 ? whole : whole + "." + fraction;
        }

        private bool TryEvaluateValueToText(IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count > 2) return false;
            if (!TryReadArrayTextFormat(tokens, out bool strict, out result)) return false;
            if (result.IsError) return true;
            if (!TryResolveFormulaArgument(tokens[0], out FormulaArgumentValue value) || value.IsUnresolvedFormula) return false;
            result = new FormulaArgumentValue(null, ArrayTextElement(value, strict));
            return true;
        }

        private bool TryEvaluateArrayToText(IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count > 2) return false;
            if (!TryReadArrayTextFormat(tokens, out bool strict, out result)) return false;
            if (result.IsError) return true;
            if (!TryEvaluateArrayValue(tokens[0], 0, out FormulaArrayValue array, preserveScalarValue: true)) return false;
            var builder = new StringBuilder();
            if (strict) builder.Append('{');
            for (int row = 0; row < array.Rows; row++) {
                for (int column = 0; column < array.Columns; column++) {
                    FormulaArgumentValue value = array.Values[row * array.Columns + column];
                    if (value.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache) return false;
                    if (row > 0 || column > 0) builder.Append(!strict ? ", " : column == 0 ? ";" : ",");
                    builder.Append(ArrayTextElement(value, strict));
                }
            }
            if (strict) builder.Append('}');
            result = new FormulaArgumentValue(null, builder.ToString());
            return true;
        }

        private bool TryReadArrayTextFormat(IReadOnlyList<string> tokens, out bool strict, out FormulaArgumentValue error) {
            strict = false;
            error = default;
            if (tokens.Count < 2 || string.IsNullOrWhiteSpace(tokens[1])) return true;
            if (!TryFinancialScalar(tokens[1], out double format, out error, allowBoolean: false)) return false;
            if (error.IsError) return true;
            if (format is not (0 or 1)) { error = FormulaArgumentValue.Error("#VALUE!"); return true; }
            strict = format == 1;
            return true;
        }

        private static string ArrayTextElement(FormulaArgumentValue value, bool strict) {
            if (!value.HasValue) return string.Empty;
            string text = FormulaValueToText(value);
            bool isText = !value.IsError && !value.IsBoolean && (!value.Number.HasValue || value.SourceCellKind == ExcelCellDataKind.Text);
            return strict && isText ? "\"" + text.Replace("\"", "\"\"") + "\"" : text;
        }

        private static readonly string[] ThaiDigits = { "ศูนย์", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า" };
        private static readonly string[] ThaiPlaces = { string.Empty, "สิบ", "ร้อย", "พัน", "หมื่น", "แสน" };

        private static string FormatBahtText(double amount) {
            double rounded = RoundAtDigits(Math.Abs(amount), 2, MidpointRounding.AwayFromZero);
            double baht = Math.Floor(rounded);
            int satang = (int)Math.Round((rounded - baht) * 100);
            if (satang == 100) { baht++; satang = 0; }
            var builder = new StringBuilder();
            if (amount < 0 && (baht > 0 || satang > 0)) builder.Append("ลบ");
            if (baht > 0) builder.Append(ThaiNumber(baht)).Append("บาท");
            if (satang > 0) builder.Append(ThaiNumber(satang)).Append("สตางค์");
            else if (baht > 0) builder.Append("ถ้วน");
            else builder.Append(ThaiDigits[0]).Append("บาทถ้วน");
            return builder.ToString();
        }

        // Thai numbers group by millions; each group spells its own digits with place words.
        private static string ThaiNumber(double value) {
            string digits = value.ToString("F0", CultureInfo.InvariantCulture);
            var builder = new StringBuilder();
            int groups = (digits.Length + 5) / 6;
            int firstLength = digits.Length - (groups - 1) * 6;
            for (int group = 0, start = 0; group < groups; group++) {
                int length = group == 0 ? firstLength : 6;
                builder.Append(ThaiGroup(digits.Substring(start, length)));
                start += length;
                if (group < groups - 1) builder.Append("ล้าน");
            }
            return builder.ToString();
        }

        private static string ThaiGroup(string digits) {
            var builder = new StringBuilder();
            bool higherDigit = false;
            for (int index = 0; index < digits.Length; index++) {
                int digit = digits[index] - '0';
                int place = digits.Length - 1 - index;
                if (digit == 0) continue;
                if (place == 1) {
                    builder.Append(digit == 1 ? string.Empty : digit == 2 ? "ยี่" : ThaiDigits[digit]).Append(ThaiPlaces[1]);
                } else if (place == 0) {
                    builder.Append(digit == 1 && higherDigit ? "เอ็ด" : ThaiDigits[digit]);
                } else {
                    builder.Append(ThaiDigits[digit]).Append(ThaiPlaces[place]);
                }
                higherDigit = true;
            }
            return builder.ToString();
        }
    }
}
