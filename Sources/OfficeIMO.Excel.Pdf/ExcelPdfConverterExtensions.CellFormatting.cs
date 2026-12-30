namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static string FormatCellValue(object? value, ExcelCellStyleInfo? style, string emptyCellText, ExcelDateSystem dateSystem, CultureInfo? culture) {
            if (value == null) {
                return emptyCellText;
            }
            if (value is bool boolean) return boolean ? "TRUE" : "FALSE";
            if (value is string text) {
                // An empty string also stands for a value a conditional format hides.
                return text.Length > 0 && !ExcelFormulaShape.IsErrorLiteral(text) && OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.AddsTextLiterals(style?.NumberFormatCode)
                    ? OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.FormatTextValue(text, style!.NumberFormatCode) : text;
            }

            string? formatCode = style?.NumberFormatCode;
            if (!string.IsNullOrWhiteSpace(formatCode)) {
                string? formatted = TryFormatCellValue(value, style!, formatCode!, dateSystem, culture);
                if (formatted != null) {
                    return formatted;
                }
            }

            if (value is double or float or decimal && TryGetDouble(value, out double generalNumber) &&
                FormatGeneralNumber(generalNumber, 11, culture) is string general) {
                // Excel's General format shows at most eleven characters.
                return general;
            }

            // A date outside the range of the culture's calendar has no text in that calendar.
            if (value is DateTime date) culture = OfficeIMO.Internal.OfficeDateText.CultureFor(date, culture);
            if (value is IFormattable formattable) {
                return formattable.ToString(null, culture ?? CultureInfo.InvariantCulture) ?? emptyCellText;
            }

            return value.ToString() ?? emptyCellText;
        }

        private static string? TryFormatCellValue(object value, ExcelCellStyleInfo style, string formatCode, ExcelDateSystem dateSystem, CultureInfo? culture) {
            if (string.Equals(formatCode, "General", StringComparison.OrdinalIgnoreCase) || formatCode == "@") return null;
            double number;
            if (value is DateTime date) {
                // Styled reads keep numeric serials. A DateTime here is an explicit
                // ISO date cell, so retain its ticks instead of round-tripping through OA.
                number = ExcelDateSystemConverter.ToSerialForDisplay(date, dateSystem);
                // A time without a date is read as that time on the base date, and shown like the fraction it stands for.
                if (date.Date == new DateTime(1899, 12, 30)) {
                    number = date.TimeOfDay.TotalDays;
                    date = ExcelDateSystemConverter.FromSerialForDisplay(number, dateSystem);
                }
                string section = OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.SelectNumberFormatSection(
                    formatCode, number < 0 ? 1 : number == 0 ? 2 : 0, number, out _);
                if (ExcelNumberFormatDisplay.IsDateNumberFormat(style.NumberFormatId, section)
                    && !OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.HasElapsedTimeToken(section)) {
                    return ExcelNumberFormatDisplay.FormatDateTimeText(date, style.NumberFormatId, formatCode, number, dateSystem, culture);
                }
            } else if (!TryGetDouble(value, out number)) {
                return null;
            }
            return ExcelNumberFormatDisplay.FormatNumericText(number, style.NumberFormatId,
                formatCode, number.ToString(culture ?? CultureInfo.InvariantCulture), dateSystem, culture);
        }

        private static bool TryGetDouble(object value, out double number) {
            switch (value) {
                case double doubleValue:
                    number = doubleValue;
                    return true;
                case float floatValue:
                    number = floatValue;
                    return true;
                case decimal decimalValue:
                    number = (double)decimalValue;
                    return true;
                case int intValue:
                    number = intValue;
                    return true;
                case long longValue:
                    number = longValue;
                    return true;
                case short shortValue:
                    number = shortValue;
                    return true;
                case byte byteValue:
                    number = byteValue;
                    return true;
                case sbyte sbyteValue:
                    number = sbyteValue;
                    return true;
                case ushort ushortValue:
                    number = ushortValue;
                    return true;
                case uint uintValue:
                    number = uintValue;
                    return true;
                case ulong ulongValue:
                    number = ulongValue;
                    return true;
                default:
                    number = default;
                    return false;
            }
        }

    }
}
