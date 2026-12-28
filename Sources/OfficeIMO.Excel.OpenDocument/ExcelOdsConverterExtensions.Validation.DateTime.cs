using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using System.Globalization;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private const int MinimumOpenFormulaDateYear = 1904;
    private const int MaximumOpenFormulaDateYear = 9956;

    private static bool TryFormatTemporalOperand(string? formula, OdsValidationValueKind kind,
        ExcelDateSystem dateSystem, out string? operand) {
        operand = null;
        string? expression = formula?.Trim();
        if (expression?.StartsWith("=", StringComparison.Ordinal) == true) {
            expression = expression.Substring(1).TrimStart();
        }
        if (kind == OdsValidationValueKind.Date
            && TryParseDateOperand(expression, ',', out DateTime constantDate)) {
            operand = FormatDateOperand(constantDate);
            return true;
        }
        if (kind == OdsValidationValueKind.Time
            && TryParseTimeOperand(expression, ',', out TimeSpan constantTime)) {
            operand = FormatTimeOperand(constantTime);
            return true;
        }
        if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(formula, NumberStyles.Float, CultureInfo.InvariantCulture, out double serial)
            || double.IsNaN(serial) || double.IsInfinity(serial)) return false;

        if (kind == OdsValidationValueKind.Date) {
            // The OLE and Excel 1900 calendars differ before March 1900. OpenFormula
            // guarantees DATE only for years 1904 through 9956.
            if (serial != Math.Truncate(serial)) return false;
            DateTime date;
            try {
                date = ExcelDateSystemConverter.FromSerial(serial, dateSystem);
            } catch (ArgumentException) {
                return false;
            }
            if (date.Year < MinimumOpenFormulaDateYear || date.Year > MaximumOpenFormulaDateYear) return false;
            operand = FormatDateOperand(date);
            return true;
        }

        if (kind != OdsValidationValueKind.Time || serial < 0 || serial >= 1) return false;
        double seconds = serial * 86400d;
        double rounded = Math.Round(seconds);
        // OpenFormula TIME permits evaluators to truncate fractional seconds.
        if (rounded >= 86400d || Math.Abs(seconds - rounded) > 0.0000001d) return false;
        var time = TimeSpan.FromSeconds(rounded);
        operand = FormatTimeOperand(time);
        return true;
    }

    private static string FormatDateOperand(DateTime date) =>
        string.Format(CultureInfo.InvariantCulture, "DATE({0};{1};{2})",
            date.Year, date.Month, date.Day);

    private static string FormatTimeOperand(TimeSpan time) =>
        string.Format(CultureInfo.InvariantCulture, "TIME({0};{1};{2})",
            time.Hours, time.Minutes, time.Seconds);

    private static bool TryParseDateOperand(string? operand, out DateTime value) =>
        TryParseDateOperand(operand, ';', out value);

    private static bool TryParseDateOperand(string? operand, char separator, out DateTime value) {
        value = default;
        if (!TrySplitTemporalFunction(operand, "DATE", separator, out string[]? arguments)
            || !int.TryParse(arguments![0], NumberStyles.Integer, CultureInfo.InvariantCulture, out int year)
            || !int.TryParse(arguments[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out int month)
            || !int.TryParse(arguments[2], NumberStyles.Integer, CultureInfo.InvariantCulture, out int day)
            || year < MinimumOpenFormulaDateYear || year > MaximumOpenFormulaDateYear) return false;
        try {
            value = new DateTime(year, month, day);
            return true;
        } catch (ArgumentOutOfRangeException) {
            return false;
        }
    }

    private static bool TryParseTimeOperand(string? operand, out TimeSpan value) =>
        TryParseTimeOperand(operand, ';', out value);

    private static bool TryParseTimeOperand(string? operand, char separator, out TimeSpan value) {
        value = default;
        if (!TrySplitTemporalFunction(operand, "TIME", separator, out string[]? arguments)
            || !int.TryParse(arguments![0], NumberStyles.Integer, CultureInfo.InvariantCulture, out int hours)
            || !int.TryParse(arguments[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out int minutes)
            || !decimal.TryParse(arguments[2], NumberStyles.AllowDecimalPoint,
                CultureInfo.InvariantCulture, out decimal secondValue)
            || secondValue != decimal.Truncate(secondValue)
            || hours < 0 || hours > 23 || minutes < 0 || minutes > 59
            || secondValue < 0 || secondValue > 59) return false;
        int seconds = (int)secondValue;
        value = new TimeSpan(hours, minutes, seconds);
        return true;
    }

    private static bool TryParseOptionalDateOperand(string? operand, out DateTime? value) {
        value = null;
        if (operand == null) return true;
        if (!TryParseDateOperand(operand, out DateTime parsed)) return false;
        value = parsed;
        return true;
    }

    private static bool TryParseOptionalTimeOperand(string? operand, out TimeSpan? value) {
        value = null;
        if (operand == null) return true;
        if (!TryParseTimeOperand(operand, out TimeSpan parsed)) return false;
        value = parsed;
        return true;
    }

    /// <summary>Whether an operand is a date or time of plain numbers. Those outside the range that both formats read alike stay a reported loss.</summary>
    private static bool IsTemporalConstant(string? operand, char separator) {
        string? text = operand?.Trim().TrimStart('=');
        return (TrySplitTemporalFunction(text, "DATE", separator, out string[]? parts) || TrySplitTemporalFunction(text, "TIME", separator, out parts))
            && parts!.All(static part => decimal.TryParse(part, NumberStyles.Float, CultureInfo.InvariantCulture, out _));
    }

    private static bool TrySplitTemporalFunction(string? operand, string name, char separator,
        out string[]? arguments) {
        arguments = null;
        string text = operand?.Trim() ?? string.Empty;
        if (!text.StartsWith(name, StringComparison.OrdinalIgnoreCase)) return false;
        text = text.Substring(name.Length).TrimStart();
        if (text.Length < 2 || text[0] != '(' || text[text.Length - 1] != ')') return false;
        string[] parts = text.Substring(1, text.Length - 2).Split(separator);
        if (parts.Length != 3) return false;
        for (int index = 0; index < parts.Length; index++) {
            parts[index] = parts[index].Trim();
            if (parts[index].Length == 0) return false;
        }
        arguments = parts;
        return true;
    }
}
