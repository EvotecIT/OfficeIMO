using System.Diagnostics.CodeAnalysis;
using System.Globalization;

namespace OfficeIMO.Csv;

internal static partial class CsvDataProjectionConverter
{
#if NET8_0_OR_GREATER
    internal static object ConvertTextSpan(
        ReadOnlySpan<char> text,
        CsvDataColumnProjection column,
        int rowIndex,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        DataMappingErrorValuePolicy errorValuePolicy = DataMappingErrorValuePolicy.Include)
    {
        if (text.Length == 0 &&
            (column.ConversionKind != CsvDataConversionKind.String || column.SchemaColumn?.IsRequired == true))
        {
            return GetDirectMissingValue(column, rowIndex);
        }

        switch (column.ConversionKind)
        {
            case CsvDataConversionKind.String:
                return text.ToString();
            case CsvDataConversionKind.Int32:
                if (TryParseInt32(text, culture, out var int32))
                {
                    return int32;
                }

                break;
            case CsvDataConversionKind.Int64 when TryParseInt64(text, culture, out var int64):
                return int64;
            case CsvDataConversionKind.Int16 when short.TryParse(text, NumberStyles.Any, culture, out var int16):
                return int16;
            case CsvDataConversionKind.Byte when byte.TryParse(text, NumberStyles.Any, culture, out var byteValue):
                return byteValue;
            case CsvDataConversionKind.Boolean:
                if (bool.TryParse(text, out var boolean))
                {
                    return boolean;
                }

                if (text.Length == 1 && (text[0] == '0' || text[0] == '1'))
                {
                    return text[0] == '1';
                }

                break;
            case CsvDataConversionKind.Double when TryParseDouble(text, culture, out double doubleValue):
                return doubleValue;
            case CsvDataConversionKind.Decimal when TryParseDecimal(text, culture, out var decimalValue):
                return decimalValue;
            case CsvDataConversionKind.Single when float.TryParse(text, NumberStyles.Any, culture, out float singleValue):
                return singleValue;
            case CsvDataConversionKind.DateTime when TryParseDateTime(text, culture, dateTimeFormats, out var dateTime):
                return dateTime;
            case CsvDataConversionKind.Guid when Guid.TryParse(text, out var guid):
                return guid;
            default:
                return ConvertValue(text.ToString(), column, rowIndex, culture, dateTimeFormats, errorValuePolicy);
        }

        var value = text.ToString();
        throw CreateConversionException(column, rowIndex, value, errorValuePolicy);
    }

    /// <summary>
    /// Parses a numeric column's UTF-8 text with the styles and culture <see cref="ConvertTextSpan"/>
    /// uses for the same characters. Returns false for other columns and for text that does not
    /// parse, which the character path then converts or reports.
    /// </summary>
    internal static bool TryConvertUtf8Number(
        ReadOnlySpan<byte> text,
        CsvDataConversionKind kind,
        CultureInfo culture,
        [NotNullWhen(true)] out object? value)
    {
        if (ReferenceEquals(culture, CultureInfo.InvariantCulture))
        {
            switch (kind)
            {
                case CsvDataConversionKind.Int32 when CsvInvariantNumber.TryParse(text, out int plainInt32):
                    value = plainInt32;
                    return true;
                case CsvDataConversionKind.Int64 when CsvInvariantNumber.TryParse(text, out long plainInt64):
                    value = plainInt64;
                    return true;
                case CsvDataConversionKind.Double when CsvInvariantNumber.TryParse(text, out double plainDouble):
                    value = plainDouble;
                    return true;
                case CsvDataConversionKind.Decimal when CsvInvariantNumber.TryParse(text, out decimal plainDecimal):
                    value = plainDecimal;
                    return true;
            }
        }

        switch (kind)
        {
            case CsvDataConversionKind.Int32 when int.TryParse(text, NumberStyles.Any, culture, out var int32):
                value = int32;
                return true;
            case CsvDataConversionKind.Int64 when long.TryParse(text, NumberStyles.Any, culture, out var int64):
                value = int64;
                return true;
            case CsvDataConversionKind.Int16 when short.TryParse(text, NumberStyles.Any, culture, out var int16):
                value = int16;
                return true;
            case CsvDataConversionKind.Byte when byte.TryParse(text, NumberStyles.Any, culture, out var byteValue):
                value = byteValue;
                return true;
            case CsvDataConversionKind.Double when double.TryParse(text, NumberStyles.Any, culture, out double doubleValue):
                value = doubleValue;
                return true;
            case CsvDataConversionKind.Decimal when decimal.TryParse(text, NumberStyles.Any, culture, out var decimalValue):
                value = decimalValue;
                return true;
            case CsvDataConversionKind.Single when float.TryParse(text, NumberStyles.Any, culture, out float singleValue):
                value = singleValue;
                return true;
        }

        value = null;
        return false;
    }

    internal static bool IsNumber(CsvDataConversionKind kind) => kind is CsvDataConversionKind.Int32 or CsvDataConversionKind.Int64
        or CsvDataConversionKind.Int16 or CsvDataConversionKind.Byte or CsvDataConversionKind.Double
        or CsvDataConversionKind.Decimal or CsvDataConversionKind.Single;

    internal static bool TryParseInt32(ReadOnlySpan<char> text, CultureInfo culture, out int value) =>
        (ReferenceEquals(culture, CultureInfo.InvariantCulture) && CsvInvariantNumber.TryParse(text, out value)) ||
        int.TryParse(text, NumberStyles.Any, culture, out value);

    internal static bool TryParseInt64(ReadOnlySpan<char> text, CultureInfo culture, out long value) =>
        (ReferenceEquals(culture, CultureInfo.InvariantCulture) && CsvInvariantNumber.TryParse(text, out value)) ||
        long.TryParse(text, NumberStyles.Any, culture, out value);

    internal static bool TryParseDecimal(ReadOnlySpan<char> text, CultureInfo culture, out decimal value) =>
        (ReferenceEquals(culture, CultureInfo.InvariantCulture) && CsvInvariantNumber.TryParse(text, out value)) ||
        decimal.TryParse(text, NumberStyles.Any, culture, out value);

    internal static bool TryParseDouble(ReadOnlySpan<char> text, CultureInfo culture, out double value) =>
        (ReferenceEquals(culture, CultureInfo.InvariantCulture) && CsvInvariantNumber.TryParse(text, out value)) ||
        double.TryParse(text, NumberStyles.Any, culture, out value);

    internal static bool TryParseDateTime(
        ReadOnlySpan<char> text,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        out DateTime dateTime)
    {
        if (dateTimeFormats is { Count: > 0 } &&
            DateTime.TryParseExact(text, DateTimeFormatList.ToArray(dateTimeFormats), culture, DateTimeStyles.RoundtripKind, out dateTime))
        {
            return true;
        }

        if (!DateTimeFormatList.AllowsOther(dateTimeFormats))
        {
            dateTime = default;
            return false;
        }

        if (TryParsePlainDateTime(text, culture, dateTimeFormats, out dateTime))
        {
            return true;
        }

        // ISO 8601 text, the writers' default, is Gregorian whatever the culture's calendar.
        if (IsIsoDate(text) && DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out dateTime))
        {
            return true;
        }

        return DateTime.TryParse(text, culture, DateTimeStyles.RoundtripKind, out dateTime);
    }

    /// <summary>Reads the common invariant date spellings without the framework parser; false leaves the text to it.</summary>
    internal static bool TryParsePlainDateTime(
        ReadOnlySpan<char> text,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        out DateTime dateTime)
    {
        dateTime = default;
        return dateTimeFormats is not { Count: > 0 } &&
            ReferenceEquals(culture, CultureInfo.InvariantCulture) &&
            TryParseDefaultInvariantDateTime(text, out dateTime);
    }

    private static bool TryParseDefaultInvariantDateTime(ReadOnlySpan<char> text, out DateTime dateTime)
    {
        dateTime = default;
        // This is the round-trip text the CSV writers emit for UTC and unspecified DateTime values (and the "o"
        // format): yyyy-MM-ddTHH:mm:ss with an optional fraction of up to seven digits and an optional Z.
        // Offset-bearing local values deliberately retain the framework fallback so RoundtripKind semantics stay authoritative.
        bool utc = text.Length > 19 && text[text.Length - 1] == 'Z';
        int fractionEnd = utc ? text.Length - 1 : text.Length;
        if (text.Length >= 19 && fractionEnd <= 27 &&
            text[4] == '-' &&
            text[7] == '-' &&
            text[10] == 'T' &&
            text[13] == ':' &&
            text[16] == ':' &&
            (fractionEnd == 19 || (fractionEnd > 20 && text[19] == '.')) &&
            TryParseFourDigits(text, 0, out var roundTripYear) &&
            TryParseTwoDigits(text, 5, out var roundTripMonth) &&
            TryParseTwoDigits(text, 8, out var roundTripDay) &&
            TryParseTwoDigits(text, 11, out var roundTripHour) &&
            TryParseTwoDigits(text, 14, out var roundTripMinute) &&
            TryParseTwoDigits(text, 17, out var roundTripSecond) &&
            TryParseFractionTicks(text, fractionEnd, out var fractionalTicks))
        {
            try
            {
                var kind = utc ? DateTimeKind.Utc : DateTimeKind.Unspecified;
                dateTime = new DateTime(
                    roundTripYear,
                    roundTripMonth,
                    roundTripDay,
                    roundTripHour,
                    roundTripMinute,
                    roundTripSecond,
                    kind).AddTicks(fractionalTicks);
                return true;
            }
            catch (ArgumentOutOfRangeException)
            {
                dateTime = default;
                return false;
            }
        }

        if (text.Length == 10 &&
            text[4] == '-' &&
            text[7] == '-' &&
            TryParseFourDigits(text, 0, out var isoYear) &&
            TryParseTwoDigits(text, 5, out var isoMonth) &&
            TryParseTwoDigits(text, 8, out var isoDay))
        {
            try
            {
                dateTime = new DateTime(isoYear, isoMonth, isoDay);
                return true;
            }
            catch (ArgumentOutOfRangeException)
            {
                dateTime = default;
                return false;
            }
        }

        if (text.Length != DefaultInvariantDateTimeFormat.Length ||
            text[2] != '/' ||
            text[5] != '/' ||
            text[10] != ' ' ||
            text[13] != ':' ||
            text[16] != ':' ||
            !TryParseTwoDigits(text, 0, out var month) ||
            !TryParseTwoDigits(text, 3, out var day) ||
            !TryParseFourDigits(text, 6, out var year) ||
            !TryParseTwoDigits(text, 11, out var hour) ||
            !TryParseTwoDigits(text, 14, out var minute) ||
            !TryParseTwoDigits(text, 17, out var second))
        {
            return false;
        }

        try
        {
            dateTime = new DateTime(year, month, day, hour, minute, second);
            return true;
        }
        catch (ArgumentOutOfRangeException)
        {
            dateTime = default;
            return false;
        }
    }

    private static bool TryParseTwoDigits(ReadOnlySpan<char> text, int offset, out int value)
    {
        var tens = text[offset] - '0';
        var ones = text[offset + 1] - '0';
        if ((uint)tens > 9 || (uint)ones > 9)
        {
            value = 0;
            return false;
        }

        value = tens * 10 + ones;
        return true;
    }

    private static bool TryParseFourDigits(ReadOnlySpan<char> text, int offset, out int value)
    {
        value = 0;
        for (var i = 0; i < 4; i++)
        {
            var digit = text[offset + i] - '0';
            if ((uint)digit > 9)
            {
                return false;
            }

            value = (value * 10) + digit;
        }

        return true;
    }

    /// <summary>Reads the fraction digits between position 20 and <paramref name="end"/> as ticks; no fraction is zero ticks.</summary>
    private static bool TryParseFractionTicks(ReadOnlySpan<char> text, int end, out long value)
    {
        value = 0;
        int digits = end - 20;
        for (var index = 0; index < digits; index++)
        {
            var digit = text[20 + index] - '0';
            if ((uint)digit > 9)
            {
                value = 0;
                return false;
            }

            value = (value * 10) + digit;
        }

        for (var index = digits < 0 ? 7 : digits; index < 7; index++)
        {
            value *= 10;
        }

        return true;
    }
#endif
}
