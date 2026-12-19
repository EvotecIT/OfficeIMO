using System.Globalization;

namespace OfficeIMO.Core.Internal;

/// <summary>Reads and writes the ISO 8601 timestamps that comments and tracked changes store.</summary>
/// <remarks>The same rule as document properties: a value without an offset is UTC, and values are written in UTC.</remarks>
internal static class OfficeTimestamp {
    /// <summary>Parses a stored timestamp independently of the current culture. Null for a missing or unreadable value.</summary>
    internal static DateTimeOffset? Parse(string? value) =>
        DateTimeOffset.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out DateTimeOffset parsed) ? parsed : null;

    /// <summary>Formats the instant in UTC, with a fraction only when it has one.</summary>
    internal static string Format(DateTimeOffset value) =>
        value.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss.FFFFFFF'Z'", CultureInfo.InvariantCulture);
}
