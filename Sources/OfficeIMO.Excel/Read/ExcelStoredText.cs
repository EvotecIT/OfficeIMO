using System.Globalization;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    /// <summary>A forward-only worksheet reader that can return a field's stored text without converting it.</summary>
    internal interface IExcelStoredTextSource {
        /// <summary>Returns the current row's stored text for the field, or an empty string for a blank cell.</summary>
        string GetStoredText(int ordinal);
    }

    /// <summary>
    /// Stored text for readers that hold a typed value instead of the worksheet's own text: binary workbooks and
    /// rows already converted for schema inference. Numbers use round-trip invariant text, dates their serial number
    /// and booleans 1 or 0, which is how worksheet XML stores them.
    /// </summary>
    internal static class ExcelStoredText {
        internal static string FromNumber(double value) => OfficeRoundTripText.Format(value, CultureInfo.InvariantCulture);

        internal static string FromBoolean(bool value) => value ? "1" : "0";

        internal static string FromValue(object? value, ExcelDateSystem dateSystem) => value switch {
            null or DBNull => string.Empty,
            string text => text,
            double number => FromNumber(number),
            float number => OfficeRoundTripText.Format(number, CultureInfo.InvariantCulture),
            bool boolean => FromBoolean(boolean),
            DateTime date => FromNumber(ExcelDateSystemConverter.ToSerial(date, dateSystem)),
            IFormattable formattable => formattable.ToString(null, CultureInfo.InvariantCulture),
            _ => value.ToString() ?? string.Empty
        };
    }
}
