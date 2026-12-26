using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateValueConversion(string token, out FormulaArgumentValue result) {
            if (!TryResolveFormulaArgument(token, out FormulaArgumentValue value) || value.IsUnresolvedFormula) {
                result = default;
                return false;
            }
            result = ConvertFormulaValue(value);
            return true;
        }

        private bool TryEvaluateValueConversionArray(string arguments, int depth, out FormulaArrayValue array) {
            array = null!;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 1 || !TryEvaluateArrayOperand(tokens[0], depth + 1, out FormulaArrayValue input)) return false;

            var converted = new FormulaArgumentValue[input.Length];
            for (int i = 0; i < converted.Length; i++) converted[i] = ConvertFormulaValue(input.Values[i]);
            array = new FormulaArrayValue(input.Rows, input.Columns, converted, isScalarArgument: input.IsScalarArgument);
            return true;
        }

        private FormulaArgumentValue ConvertFormulaValue(FormulaArgumentValue value) {
            if (value.IsError) return value;
            if (!value.HasValue) return FormulaArgumentValue.FromNumber(0);
            if (value.IsBoolean) return FormulaArgumentValue.Error("#VALUE!");
            if (value.Number.HasValue && value.SourceCellKind != ExcelCellDataKind.Text) {
                return IsFinite(value.Number.Value) ? FormulaArgumentValue.FromNumber(value.Number.Value) : FormulaArgumentValue.Error("#VALUE!");
            }

            string text = (value.Text ?? string.Empty).Trim();
            if (TryParseValueFormattedNumber(text, out double number)
                || TryParseValueCalendarText(text, out number)
                || TryParseValueTimeText(text, out number)) return FormulaArgumentValue.FromNumber(number);
            return FormulaArgumentValue.Error("#VALUE!");
        }

        private static bool TryParseValueFormattedNumber(string text, out double number) {
            number = 0;
            if (text.Length == 0) return false;
            bool parentheses = text[0] == '(' && text[text.Length - 1] == ')';
            if (parentheses) text = text.Substring(1, text.Length - 2).Trim();
            int last = text.Length - 1;
            bool percent = last >= 0 && text[last] == '%';
            if (percent) text = text.Substring(0, last).TrimEnd();
            bool negative = !parentheses && text.StartsWith("-$", StringComparison.Ordinal);
            if (negative) text = text.Substring(1);
            if (text.StartsWith("$", StringComparison.Ordinal)) text = text.Substring(1).TrimStart();
            if (TryParseMixedFraction(text, out number)) {
                if (percent) return false;
            } else if (!TryParseValueFunctionNumber(text, out number) || !IsFinite(number)) return false;

            // Excel rejects scientific notation that underflows its numeric range, while an explicit zero is valid.
            if (number == 0) {
                int exponent = text.IndexOf('E');
                if (exponent < 0) exponent = text.IndexOf('e');
                for (int i = 0; i < exponent; i++) {
                    if (text[i] is >= '1' and <= '9') return false;
                }
            }
            if (percent) number /= 100;
            if (parentheses || negative) number = -number;
            return true;
        }

        /// <summary>Reads a whole number and a fraction, as in "1 1/2". A fraction alone is a date.</summary>
        private static bool TryParseMixedFraction(string text, out double number) {
            number = 0;
            int space = text.IndexOf(' '), slash = text.IndexOf('/');
            if (space < 1 || slash < space
                || !int.TryParse(text.Substring(0, space), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int whole)
                || !int.TryParse(text.Substring(space + 1, slash - space - 1), NumberStyles.AllowLeadingWhite, CultureInfo.InvariantCulture, out int numerator)
                || !int.TryParse(text.Substring(slash + 1), NumberStyles.None, CultureInfo.InvariantCulture, out int denominator)
                || denominator == 0) return false;
            double fraction = (double)numerator / denominator;
            number = text[0] == '-' ? whole - fraction : whole + fraction;
            return true;
        }

        private static bool TryParseValueFunctionNumber(string text, out double number) {
            string normalized = text.Trim();
            if (normalized.Length == 0) {
                number = 0;
                return false;
            }
            normalized = normalized.Replace(",", string.Empty);
            return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(normalized, NumberStyles.Float, CultureInfo.InvariantCulture, out number);
        }

        private bool TryParseValueCalendarText(string text, out double number) {
            number = 0;
            int month = text.IndexOf(' ') + 1, year = month > 1 && month < text.Length && char.IsLetter(text[month]) ? text.IndexOf(' ', month) : -1;
            if (year > 0) text = text.Substring(0, month - 1) + "-" + text.Substring(month, year - month) + "-" + text.Substring(year + 1);
            if (text.Length < 8 || text.IndexOf('-') < 0 && text.IndexOf('/') < 0) return false;
            int separator = text.IndexOf(' ');
            string day = separator < 0 ? text : text.Substring(0, separator);
            double time = 0;
            if (separator >= 0 && !TryParseValueTimeText(text.Substring(separator + 1).TrimStart(), out time)) return false;

            if (day.Equals("1900-02-29", StringComparison.Ordinal)) {
                if (_excelDocument.DateSystem != ExcelDateSystem.NineteenHundred) return false;
                number = 60 + time;
                return true;
            }

            if (!DateTime.TryParseExact(day, ValueCalendarFormats, CultureInfo.InvariantCulture, DateTimeStyles.None,
                out DateTime date)) return false;
            double serial = ToExcelDateSerial(date);
            if (serial < (_excelDocument.DateSystem == ExcelDateSystem.NineteenHundred ? 1 : 0)) return false;
            number = serial + time;
            return true;
        }

        private static readonly string[] ValueCalendarFormats = {
            "yyyy-M-d", "yyyy/M/d", "M/d/yyyy", "d-MMM-yyyy", "d-MMMM-yyyy"
        };

        private static bool TryParseValueTimeText(string text, out double number) {
            number = 0;
            bool am = text.EndsWith(" AM", StringComparison.OrdinalIgnoreCase);
            bool pm = text.EndsWith(" PM", StringComparison.OrdinalIgnoreCase);
            bool meridiem = am || pm;
            if (meridiem) text = text.Substring(0, text.Length - 3);
            else if (text.IndexOf(':') < 0) return false;

            string[] parts = text.Split(':');
            if (parts.Length > 3 || !int.TryParse(parts[0], NumberStyles.None, CultureInfo.InvariantCulture, out int hours)) return false;
            int minutes = 0;
            double seconds = 0;
            if (parts.Length > 1 && !int.TryParse(parts[1], NumberStyles.None, CultureInfo.InvariantCulture, out minutes)) return false;
            if (parts.Length == 3 && !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(parts[2], NumberStyles.AllowDecimalPoint,
                CultureInfo.InvariantCulture, out seconds)) return false;
            if (meridiem) {
                if (hours < 1 || hours > 12) return false;
                hours = hours % 12 + (pm ? 12 : 0);
            }
            number = (hours * 3600d + minutes * 60d + seconds) / 86400d;
            return IsFinite(number);
        }
    }
}
