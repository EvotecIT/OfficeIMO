namespace OfficeIMO.Email;

/// <summary>
/// Converts between UTC times and the 100-nanosecond counts since 1601 that Outlook files store. The framework asks Windows
/// about leap seconds for every value, which costs far more than the conversion.
/// </summary>
internal static class EmailFileTime {
    private const long Epoch = 504_911_232_000_000_000;

    internal static long FromUtc(DateTime utc) {
        long value = utc.Ticks - Epoch;
        // The framework reports a time before 1601.
        return value >= 0 ? value : utc.ToFileTimeUtc();
    }

    internal static DateTime ToUtc(long fileTime) =>
        fileTime >= 0 && fileTime <= DateTime.MaxValue.Ticks - Epoch
            ? new DateTime(fileTime + Epoch, DateTimeKind.Utc) : DateTime.FromFileTimeUtc(fileTime);
}
