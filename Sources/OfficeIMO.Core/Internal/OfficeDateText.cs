using System.Globalization;

namespace OfficeIMO.Internal;

/// <summary>Writes dates as text for people to read, with the culture of the export.</summary>
internal static class OfficeDateText {
    /// <summary>
    /// The culture whose own patterns write the date. Null, for the fixed invariant form, when the export has no culture or the
    /// invariant one, and when the calendar of the culture cannot hold the date.
    /// </summary>
    internal static CultureInfo? CultureFor(DateTime value, CultureInfo? culture) {
        if (culture == null || IsInvariant(culture)) return null;
        Calendar calendar = culture.DateTimeFormat.Calendar;
        return value < calendar.MinSupportedDateTime || value > calendar.MaxSupportedDateTime ? null : culture;
    }

    /// <summary>Writes <paramref name="value"/> with the culture, or invariantly when its calendar cannot hold the date.</summary>
    internal static string Format(DateTime value, CultureInfo culture, string format) =>
        value.ToString(format, CultureFor(value, culture) ?? CultureInfo.InvariantCulture);

    // Cultures are equal by name, so a copy of the invariant culture with its own date settings needs a closer look.
    private static bool IsInvariant(CultureInfo culture) {
        CultureInfo invariant = CultureInfo.InvariantCulture;
        if (!culture.Equals(invariant)) return false;
        if (culture.IsReadOnly) return true;
        DateTimeFormatInfo date = culture.DateTimeFormat, standard = invariant.DateTimeFormat;
        return date.ShortDatePattern == standard.ShortDatePattern && date.LongDatePattern == standard.LongDatePattern &&
            date.ShortTimePattern == standard.ShortTimePattern && date.LongTimePattern == standard.LongTimePattern &&
            date.AbbreviatedDayNames.SequenceEqual(standard.AbbreviatedDayNames) && date.DayNames.SequenceEqual(standard.DayNames) &&
            date.AbbreviatedMonthNames.SequenceEqual(standard.AbbreviatedMonthNames) && date.MonthNames.SequenceEqual(standard.MonthNames);
    }

    /// <summary>
    /// Writes <paramref name="value"/> with <paramref name="cultureFormat"/> in the culture, or with
    /// <paramref name="invariantFormat"/> when <see cref="CultureFor"/> has none.
    /// </summary>
    internal static string Format(DateTime value, CultureInfo? culture, string invariantFormat, string cultureFormat) =>
        CultureFor(value, culture) is { } supported
            ? value.ToString(cultureFormat, supported)
            : value.ToString(invariantFormat, CultureInfo.InvariantCulture);
}
