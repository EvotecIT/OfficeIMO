using System.Globalization;

namespace OfficeIMO.Spreadsheet;

internal static partial class SpreadsheetNumberFormatDisplay {
    private static readonly DateTime Early1900Epoch = new DateTime(1899, 12, 31);
    private static readonly DateTime SerialEpoch = new DateTime(1899, 12, 30);

    /// <summary>The days between the first days of the 1900 and the 1904 date system.</summary>
    internal const double Date1904Offset = 1462D;

    /// <summary>What a date or time section shows for a serial outside the 1900 date system, such as a negative value.</summary>
    internal const string InvalidDateDisplay = "#####";

    /// <summary>
    /// Formats a 1900-date-system spreadsheet value, such as a cached chart value, as spreadsheet cells display it:
    /// numeric sections with conditions, fractions and exponents, and date, time and elapsed-time sections.
    /// Returns null when the format cannot represent the value. With <paramref name="date1904"/> dates count from 1904.
    /// </summary>
    internal static string? FormatSerialValue(double value, string formatCode, IFormatProvider? provider = null, bool date1904 = false) {
        if (double.IsNaN(value) || double.IsInfinity(value) || string.IsNullOrEmpty(formatCode)) return null;
        provider ??= CultureInfo.InvariantCulture;
        if (TryFormatElapsedValue(value, formatCode, out string elapsed, provider)) return elapsed;
        string section = SelectNumberFormatSection(formatCode, value < 0 ? 1 : value == 0 ? 2 : 0, value, out _);
        if (HasElapsedTimeToken(section)) return null;
        if (!IsDateTimeSection(section)) return FormatNumericValue(value, formatCode, provider);
        if (!TryConvertSerial(date1904 ? value + Date1904Offset : value, HasSecondToken(section), out DateTime date)) return InvalidDateDisplay;
        // Office shows a serial below one as day 0 of January 1900, not as the last day of 1899.
        bool dayZero = date < Early1900Epoch.AddDays(1);
        return FormatDateTimeValue(dayZero ? date.AddDays(1) : date, formatCode, value, provider, dayZero);
    }

    /// <summary>Whether a format section shows a date or time rather than a number.</summary>
    internal static bool IsDateTimeSection(string section) {
        var syntax = SpreadsheetNumberFormatSyntax.Parse(section);
        if (!syntax.IsValid || !syntax.Tokens.Any(token => token.Kind == SpreadsheetNumberFormatTokenKind.DateTimeSymbol)) return false;
        // Digits after the seconds, as in hh:mm:ss.00, are fractional seconds rather than a number.
        for (int index = 0; index < syntax.Tokens.Count; index++)
            if (syntax.Tokens[index].Kind == SpreadsheetNumberFormatTokenKind.Placeholder && !IsFractionalSecond(syntax.Tokens, index)) return false;
        return true;
    }

    /// <summary>
    /// Converts a 1900-date-system serial. Serial 60 is Excel's fictitious February 29, 1900, shown as February 28;
    /// earlier serials count from December 31, 1899. An <paramref name="exact"/> time is not rounded to milliseconds,
    /// which a format that shows seconds would round a second time.
    /// </summary>
    private static bool TryConvertSerial(double serial, bool exact, out DateTime date) {
        date = default;
        if (double.IsNaN(serial) || serial < 0D || serial >= 2958466D) return false;
        try {
            // FromOADate rounds to the millisecond, so a serial just below the limit can still overflow.
            date = exact ? AddSerialDays(serial < 60D ? Early1900Epoch : SerialEpoch, serial) : serial < 60D ? Early1900Epoch.AddDays(serial) : DateTime.FromOADate(serial);
        } catch (ArgumentException) {
            return false;
        }
        return true;
    }

    /// <summary>Adds a serial to its epoch without rounding the time to milliseconds.</summary>
    internal static DateTime AddSerialDays(DateTime epoch, double serial) {
        double whole = Math.Floor(serial);
        long ticks = (long)Math.Round((serial - whole) * TimeSpan.TicksPerDay);
        // DateTime-authored millisecond boundaries can land a few ticks below
        // the intended clock value when encoded in a double day serial. Recover
        // only boundaries within half one representable serial step; retain
        // genuinely submillisecond values rather than rounding all inputs to ms.
        double magnitude = Math.Abs(serial);
        double next = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(magnitude) + 1);
        double tolerance = (next - magnitude) * TimeSpan.TicksPerDay / 2;
        long millisecondTicks = (long)Math.Round(ticks / (double)TimeSpan.TicksPerMillisecond) * TimeSpan.TicksPerMillisecond;
        if (Math.Abs(ticks - millisecondTicks) <= tolerance) ticks = millisecondTicks;
        return epoch.AddTicks((long)whole * TimeSpan.TicksPerDay + ticks);
    }

    /// <summary>
    /// Rounds a value to the displayed decimals as spreadsheets do, from its 15-significant-digit decimal form, so
    /// 1.005 with two decimals shows as 1.01 although the stored binary value is slightly below it.
    /// </summary>
    internal static double RoundForDisplay(double value, int digits) {
        double rounded = OfficeRounding.Round(value, digits, MidpointRounding.AwayFromZero);
        double scaled = Math.Abs(value) * Math.Pow(10D, digits);
        double fraction = scaled - Math.Floor(scaled);
        if (Math.Abs(fraction - 0.5D) > 1E-6D || scaled > 1E15D) return rounded;
        if (!decimal.TryParse(value.ToString("G15", CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture,
                out decimal exact)) return rounded;
        return (double)Math.Round(exact, digits, MidpointRounding.AwayFromZero);
    }
}
