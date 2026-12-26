using System.Globalization;

namespace OfficeIMO.Archives;

/// <summary>Timestamp helpers for reproducible archives.</summary>
public static class ArchiveTimestamp {
    private static readonly DateTime DosEpoch = new(1980, 1, 1, 0, 0, 0, DateTimeKind.Utc);
    private static readonly DateTime DosLatest = new(2107, 12, 31, 23, 59, 58, DateTimeKind.Utc);

    /// <summary>The environment variable defined by the reproducible-builds specification.</summary>
    internal const string SourceDateEpochVariable = "SOURCE_DATE_EPOCH";

    /// <summary>Reads SOURCE_DATE_EPOCH as a UTC time, or returns null when the variable is unset or empty.
    /// Assign the result to <see cref="ArchiveWriterOptions.Timestamp"/>, optionally with
    /// <see cref="ArchiveWriterOptions.ClampToTimestamp"/> to only cap newer times.</summary>
    /// <exception cref="FormatException">The variable is set but is not a non-negative decimal count of seconds.</exception>
    public static DateTimeOffset? FromSourceDateEpoch() => ParseSourceDateEpoch(Environment.GetEnvironmentVariable(SourceDateEpochVariable));

    internal static DateTimeOffset? ReadZipDos(ushort date, ushort time) {
        try {
            return new DateTimeOffset(1980 + (date >> 9), (date >> 5) & 15, date & 31, time >> 11,
                (time >> 5) & 63, (time & 31) * 2, TimeSpan.Zero);
        } catch (ArgumentOutOfRangeException) {
            return null;
        }
    }

    internal static (ushort Time, ushort Date) WriteDos(DateTimeOffset? time) {
        DateTime value = time?.UtcDateTime ?? DosEpoch;
        if (value < DosEpoch) value = DosEpoch;
        if (value > DosLatest) value = DosLatest;
        return ((ushort)(value.Hour << 11 | value.Minute << 5 | value.Second / 2),
            (ushort)((value.Year - 1980) << 9 | value.Month << 5 | value.Day));
    }

    internal static DateTimeOffset? ParseSourceDateEpoch(string? value) {
        if (string.IsNullOrEmpty(value)) return null;
        if (value!.Any(character => character < '0' || character > '9')
            || !long.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out long seconds)
            || seconds > 253402300799L)
            throw new FormatException(SourceDateEpochVariable + " must be a non-negative decimal number of seconds since 1970-01-01T00:00:00Z.");
        return DateTimeOffset.FromUnixTimeSeconds(seconds);
    }
}
