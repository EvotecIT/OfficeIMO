#if NETFRAMEWORK
using System.Runtime.InteropServices;
using System.Text;
#endif

namespace OfficeIMO.Email;

/// <summary>
/// Finds the system time zone named by an iCalendar TZID: an IANA or a Windows identifier, an IANA identifier after the
/// prefix of a globally unique name, or a name that Windows and Outlook show, such as "(UTC+01:00) Sarajevo, Warsaw".
/// </summary>
internal static class IcsSystemTimeZones {
    /// <summary>
    /// Resolves <paramref name="id"/> to a system zone. .NET 8 and later accept IANA and Windows identifiers on every
    /// operating system; .NET Framework knows only Windows identifiers, so an IANA identifier is first mapped through
    /// the ICU library that ships with Windows, which is the same mapping .NET 8 uses there.
    /// </summary>
    internal static bool TryFind(string id, out TimeZoneInfo zone) {
        zone = null!;
        if (string.IsNullOrWhiteSpace(id)) return false;
        id = id.Trim();
        return id[0] == '/' ? TryFindGloballyUnique(id, out zone)
            : id[0] == '(' ? TryFindDisplayName(id, out zone)
            : TryFindIdentifier(id, out zone);
    }

    /// <summary>Twice the length of the longest name.</summary>
    private const int MaximumNameLength = 64;

    // Windows names have up to six cities and less than 80 characters in English.
    private const int MaximumDisplayNameLength = 256;
    private const int MaximumCities = 10;

    /// <summary>RFC 5545 section 3.8.3.1: a leading slash marks a unique name, such as "/example.org/Europe/Warsaw".</summary>
    private static bool TryFindGloballyUnique(string id, out TimeZoneInfo zone) {
        zone = null!;
        // An identifier can become a file name on some systems.
        if (id.IndexOf("..", StringComparison.Ordinal) >= 0) return false;
        string[] parts = id.Split('/');
        // Zone names have two or three parts, as in "America/Argentina/Ushuaia". One word can name another thing than a zone.
        for (int count = Math.Min(3, parts.Length - 2); count >= 2; count--) {
            string name = string.Join("/", parts, parts.Length - count, count);
            if (name.Length <= MaximumNameLength && name[0] != '/' && TryFindIdentifier(name, out zone)) return true;
        }
        return false;
    }

    /// <summary>
    /// Finds a name in the form "(UTC+01:00) cities". The system knows the names in its own language. In others, an IANA zone
    /// for one of the cities is taken when it has the stated offset.
    /// </summary>
    private static bool TryFindDisplayName(string id, out TimeZoneInfo zone) {
        zone = null!;
        int close = id.IndexOf(')');
        if (close < 0 || !TryParseOffset(id.Substring(1, close - 1), out TimeSpan offset)) return false;
        string places = id.Substring(close + 1).Trim();
        if (places.Length is 0 or > MaximumDisplayNameLength) return false;
        foreach (TimeZoneInfo system in TimeZoneInfo.GetSystemTimeZones()) {
            int start = system.DisplayName.IndexOf(')') + 1;
            if (system.BaseUtcOffset != offset || start == 0 ||
                !string.Equals(system.DisplayName.Substring(start).Trim(), places, StringComparison.OrdinalIgnoreCase)) continue;
            zone = system;
            return true;
        }
        foreach (string place in places.Split(',').Take(MaximumCities)) {
            string name = place.Trim().Replace(' ', '_');
            if (name.Length == 0 || !name.All(character => char.IsLetter(character) || character is '_' or '-')) {
                if (TryFindRegion(place.Trim(), out zone) && zone.BaseUtcOffset == offset) return true;
                continue;
            }
            foreach (string area in Areas) {
                if (TryFindIdentifier(area + name, out zone) && zone.BaseUtcOffset == offset) return true;
            }
        }
        return TryFindRegion(places, out zone) && zone.BaseUtcOffset == offset;
    }

    private static readonly string[] Areas = {
        "Europe/", "America/", "Asia/", "Africa/", "Australia/", "Pacific/", "Atlantic/", "Indian/", "US/", "Canada/"
    };

    /// <summary>Outlook names the zones of North America, and UTC, without a city.</summary>
    private static bool TryFindRegion(string name, out TimeZoneInfo zone) {
        string? id = name.ToUpperInvariant() switch {
            "EASTERN TIME (US & CANADA)" => "Eastern Standard Time",
            "CENTRAL TIME (US & CANADA)" => "Central Standard Time",
            "MOUNTAIN TIME (US & CANADA)" => "Mountain Standard Time",
            "PACIFIC TIME (US & CANADA)" => "Pacific Standard Time",
            "ATLANTIC TIME (CANADA)" => "Atlantic Standard Time",
            "INDIANA (EAST)" => "US Eastern Standard Time",
            "COORDINATED UNIVERSAL TIME" => "UTC",
            _ => null
        };
        zone = null!;
        return id != null && TryFindIdentifier(id, out zone);
    }

    private static bool TryParseOffset(string value, out TimeSpan offset) {
        offset = TimeSpan.Zero;
        string text = value.Trim();
        if (!text.StartsWith("UTC", StringComparison.OrdinalIgnoreCase) && !text.StartsWith("GMT", StringComparison.OrdinalIgnoreCase)) return false;
        text = text.Substring(3).Trim();
        if (text.Length == 0) return true;
        if (text[0] is not ('+' or '-') || !TimeSpan.TryParseExact(text.Substring(1).Replace('.', ':'), new[] { @"h\:mm", @"hh\:mm" },
                CultureInfo.InvariantCulture, out offset)) return false;
        if (text[0] == '-') offset = offset.Negate();
        return true;
    }

    private static bool TryFindIdentifier(string id, out TimeZoneInfo zone) {
#if NET8_0_OR_GREATER
        // A display name can take many attempts, and an exception for each would be slow.
        return TimeZoneInfo.TryFindSystemTimeZoneById(id, out zone!);
#else
        zone = null!;
        try {
            zone = TimeZoneInfo.FindSystemTimeZoneById(id);
            return true;
        } catch (TimeZoneNotFoundException) {
        } catch (InvalidTimeZoneException) {
            return false;
        }
#if NETFRAMEWORK
        string? windowsId = IanaToWindowsId(id);
        if (windowsId == null || string.Equals(windowsId, id, StringComparison.OrdinalIgnoreCase)) return false;
        try {
            zone = TimeZoneInfo.FindSystemTimeZoneById(windowsId);
            return true;
        } catch (TimeZoneNotFoundException) {
        } catch (InvalidTimeZoneException) {
        }
#endif
        return false;
#endif
    }

    /// <summary>
    /// The UTC offset of a local clock time. RFC 5545 resolves a time repeated by a fall-back transition to its first
    /// occurrence, which <see cref="TimeZoneInfo.GetUtcOffset(DateTime)"/> does not: it returns the standard offset.
    /// A time skipped by a spring-forward gap keeps the offset before the gap, which is what that method returns.
    /// </summary>
    internal static TimeSpan GetUtcOffset(TimeZoneInfo zone, DateTime local) {
        if (!zone.IsAmbiguousTime(local)) return zone.GetUtcOffset(local);
        TimeSpan first = TimeSpan.MinValue;
        foreach (TimeSpan offset in zone.GetAmbiguousTimeOffsets(local)) {
            if (offset > first) first = offset;
        }
        return first;
    }

#if NETFRAMEWORK
    private static int _icuUnavailable;

    private static string? IanaToWindowsId(string id) {
        if (Volatile.Read(ref _icuUnavailable) != 0) return null;
        try {
            var buffer = new StringBuilder(128);
            int status = 0;
            int length = GetWindowsTimeZoneId(id, id.Length, buffer, buffer.Capacity, ref status);
            // ICU reports failures as positive status codes and an unknown zone as an empty result.
            return status > 0 || length <= 0 || length > buffer.Capacity ? null : buffer.ToString(0, length);
        } catch (Exception exception) when (exception is DllNotFoundException || exception is EntryPointNotFoundException) {
            // Windows versions before 10 version 1903 ship no icu.dll; IANA identifiers stay unresolved there.
            Volatile.Write(ref _icuUnavailable, 1);
            return null;
        }
    }

    [DllImport("icu.dll", EntryPoint = "ucal_getWindowsTimeZoneID", CharSet = CharSet.Unicode, ExactSpelling = true,
        CallingConvention = CallingConvention.Cdecl)]
    private static extern int GetWindowsTimeZoneId(string id, int length, StringBuilder windowsId, int capacity, ref int status);
#endif
}
