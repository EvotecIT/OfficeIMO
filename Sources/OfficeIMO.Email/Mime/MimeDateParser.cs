namespace OfficeIMO.Email;

/// <summary>Reads RFC 5322 dates, including the comments, obsolete zones and short forms that mailers still send.</summary>
internal static class MimeDateParser {
    private static readonly string[] Months = { "jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec" };
    private static readonly char[] WhiteSpace = { ' ', '\t', '\r', '\n' };

    /// <summary>Parses a header date. An unrecognized zone is read as UTC, as RFC 5322 section 4.3 recommends, and flagged.</summary>
    internal static bool TryParse(string value, out DateTimeOffset date, out bool unknownZone) {
        string text = StripComments(value);
        if (TryParseMailDate(text, out date, out unknownZone)) return true;
        unknownZone = false;
        return DateTimeOffset.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out date);
    }

    private static bool TryParseMailDate(string text, out DateTimeOffset date, out bool unknownZone) {
        date = default;
        unknownZone = false;
        string[] tokens = text.Replace(',', ' ').Split(WhiteSpace, StringSplitOptions.RemoveEmptyEntries);
        // The weekday is redundant, and some mailers write the wrong one.
        int index = tokens.Length > 0 && char.IsLetter(tokens[0][0]) ? 1 : 0;
        if (tokens.Length < index + 5 ||
            !TryNumber(tokens[index], 1, 2, out int day) ||
            !TryMonth(tokens[index + 1], out int month) ||
            !TryNumber(tokens[index + 2], 2, 4, out int year) ||
            !TryTime(tokens[index + 3], out TimeSpan time) ||
            !TryZone(tokens, index + 4, out TimeSpan offset, out unknownZone)) return false;
        if (tokens[index + 2].Length == 2) year += year < 50 ? 2000 : 1900;
        else if (tokens[index + 2].Length == 3) year += 1900;
        if (year < 1 || day < 1 || day > DateTime.DaysInMonth(year, month)) return false;
        DateTime local = new DateTime(year, month, day) + time;
        long utcTicks = local.Ticks - offset.Ticks;
        if (utcTicks < DateTime.MinValue.Ticks || utcTicks > DateTime.MaxValue.Ticks) return false;
        date = new DateTimeOffset(local, offset);
        return true;
    }

    private static bool TryMonth(string token, out int month) {
        month = token.Length < 3 ? 0 : Array.IndexOf(Months, token.Substring(0, 3).ToLowerInvariant()) + 1;
        return month > 0;
    }

    private static bool TryTime(string token, out TimeSpan time) {
        time = default;
        string[] parts = token.Split(':');
        int second = 0;
        if (parts.Length < 2 || parts.Length > 3 || !TryNumber(parts[0], 1, 2, out int hour) || hour > 23 ||
            !TryNumber(parts[1], 1, 2, out int minute) || minute > 59 ||
            parts.Length == 3 && (!TryNumber(parts[2], 1, 2, out second) || second > 60)) return false;
        // DateTimeOffset cannot hold a leap second.
        time = new TimeSpan(hour, minute, Math.Min(second, 59));
        return true;
    }

    private static bool TryZone(string[] tokens, int index, out TimeSpan offset, out bool unknown) {
        string zone = tokens[index].ToUpperInvariant();
        offset = TimeSpan.Zero;
        unknown = false;
        if (zone == "AM" || zone == "PM") return false;
        foreach (string prefix in new[] { "GMT", "UTC", "UT" }) {
            if (!zone.StartsWith(prefix, StringComparison.Ordinal)) continue;
            string rest = zone.Substring(prefix.Length);
            if (rest.Length == 0) rest = index + 1 < tokens.Length && IsSign(tokens[index + 1][0]) ? tokens[index + 1] : "+0000";
            zone = rest;
            break;
        }
        if (IsSign(zone[0])) {
            string digits = zone.Substring(1).Replace(":", string.Empty);
            // DateTimeOffset, like every zone in use, stays within 14 hours of UTC.
            if (digits.Length != 4 || !TryNumber(digits, 4, 4, out int hhmm) || hhmm % 100 > 59 || hhmm > 1400) unknown = true;
            else offset = TimeSpan.FromMinutes((zone[0] == '-' ? -1 : 1) * (hhmm / 100 * 60 + hhmm % 100));
            return true;
        }
        if (!char.IsLetter(zone[0])) return false;
        switch (zone) {
            case "Z": break;
            case "EDT": offset = TimeSpan.FromHours(-4); break;
            case "EST":
            case "CDT": offset = TimeSpan.FromHours(-5); break;
            case "CST":
            case "MDT": offset = TimeSpan.FromHours(-6); break;
            case "MST":
            case "PDT": offset = TimeSpan.FromHours(-7); break;
            case "PST": offset = TimeSpan.FromHours(-8); break;
            default: unknown = true; break;
        }
        return true;
    }

    private static bool IsSign(char value) => value == '+' || value == '-';

    private static bool TryNumber(string token, int minimumDigits, int maximumDigits, out int value) {
        value = 0;
        return token.Length >= minimumDigits && token.Length <= maximumDigits &&
            int.TryParse(token, NumberStyles.None, CultureInfo.InvariantCulture, out value);
    }

    private static string StripComments(string value) {
        if (value.IndexOf('(') < 0) return value;
        var result = new StringBuilder(value.Length);
        int depth = 0;
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            if (character == '\\' && depth > 0) index++;
            else if (character == '(') depth++;
            else if (character == ')' && depth > 0) {
                if (--depth == 0) result.Append(' ');
            } else if (depth == 0) result.Append(character);
        }
        return result.ToString();
    }
}
