using System.Globalization;
using System.Text;

namespace OfficeIMO.Email;

// RFC 5322 section 3.3 date-time, with the obsolete forms of section 4.3 that mail still carries:
// comments such as "(PST)", named and military zones, and two- and three-digit years. A date that
// names no zone is read as UTC, so the result does not depend on the machine that reads it. So is one whose
// zone is not known or not possible, as section 4.3 recommends, and the caller is told.
internal static class MimeDateParser {
    private static readonly string[] Months = {
        "jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"
    };

    internal static bool TryParse(string? value, out DateTimeOffset result, out bool unknownZone) {
        result = default;
        unknownZone = false;
        if (value == null || string.IsNullOrWhiteSpace(value)) return false;
        string text = RemoveComments(value, out _);
        if (TryParseDateTime(text, whole: false, out result, out unknownZone)) return true;
        unknownZone = false;
        return DateTimeOffset.TryParse(text, CultureInfo.InvariantCulture,
            DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeUniversal, out result);
    }

    /// <summary>
    /// Reads a date that names its day, month, year and time. The general parser takes the parts that are missing from
    /// today, or reads "02/03/2026" as one of two days, so it is asked only when nothing is left to guess. Text before or
    /// after the date makes it a sentence that has one.
    /// </summary>
    internal static bool TryParseComplete(string text, out DateTimeOffset result) {
        text = RemoveComments(text, out _).Trim();
        if (TryParseDateTime(text, whole: true, out result, out _)) return true;
        return IsComplete(text) && DateTimeOffset.TryParse(text, CultureInfo.InvariantCulture,
            DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeUniversal, out result);
    }

    /// <summary>Whether the first word can start a date: a number, or the complete or short name of a day or month.</summary>
    internal static bool StartsWithDate(string text) {
        int end = text.IndexOfAny(new[] { ' ', '\t', ',' });
        string first = end < 0 ? text : text.Substring(0, end);
        if (first.Length == 0) return false;
        if (first[0] >= '0' && first[0] <= '9') return true;
        DateTimeFormatInfo names = DateTimeFormatInfo.InvariantInfo;
        return IsDayName(first) || names.MonthNames.Concat(names.AbbreviatedMonthNames).Contains(first, StringComparer.OrdinalIgnoreCase);
    }

    private static bool IsDayName(string value) => DateTimeFormatInfo.InvariantInfo.DayNames
        .Concat(DateTimeFormatInfo.InvariantInfo.AbbreviatedDayNames).Contains(value, StringComparer.OrdinalIgnoreCase);

    private static bool IsComplete(string text) {
        if (!HasTime(text)) return false;
        // ISO 8601 and its variant with slashes.
        if (text.Length > 10 && TryParseDigits(text.Substring(0, 4), 4, 4, out _) && text[4] is '-' or '/' && text[7] == text[4] &&
            TryParseDigits(text.Substring(5, 2), 2, 2, out _) && TryParseDigits(text.Substring(8, 2), 2, 2, out _)) return true;
        // The general parser reads the month first. Another order gives the same day, or none, when these parts allow only one.
        string[] numbers = text.Split(new[] { ' ', '\t' }, 2)[0].Split('/', '-');
        if (numbers.Length == 3 && TryParseDigits(numbers[0], 1, 2, out int first) && TryParseDigits(numbers[1], 1, 2, out int second) &&
            TryParseDigits(numbers[2], 4, 4, out _)) return first == second || second > 12;
        bool hasDay = false, hasMonth = false, hasYear = false;
        foreach (string part in text.Split(new[] { ' ', '\t', ',', '-' }, StringSplitOptions.RemoveEmptyEntries)) {
            if (TryParseDigits(part, 1, 2, out _)) hasDay = true;
            // An offset such as "+0100" keeps its sign; the digits after a minus could be one, so they must look like a year.
            else if (TryParseDigits(part, 4, 4, out int year)) hasYear |= year > 1400;
            else if (GetMonth(part) > 0) hasMonth = true;
        }
        return hasDay && hasMonth && hasYear;
    }

    // The colon of a zone such as "+01:00" does not make a time.
    private static bool HasTime(string text) {
        for (int colon = text.IndexOf(':'); colon >= 0; colon = text.IndexOf(':', colon + 1)) {
            int start = colon;
            while (start > 0 && text[start - 1] >= '0' && text[start - 1] <= '9') start--;
            if (start < colon && (start == 0 || !IsSign(text[start - 1]))) return true;
        }
        return false;
    }

    private static bool TryParseDateTime(string text, bool whole, out DateTimeOffset result, out bool unknownZone) {
        result = default;
        unknownZone = false;
        // An unclosed comment is dropped only after a zone, because it may hide one.
        int unclosed = text.IndexOf('(');
        if (unclosed >= 0) text = text.Substring(0, unclosed);
        // The day of the week only restates the date, so it is not checked against it.
        int comma = text.IndexOf(',');
        if (comma >= 0) {
            if (whole && !IsDayName(text.Substring(0, comma).Trim())) return false;
            text = text.Substring(comma + 1);
        }
        // The obsolete syntax allows white space and comments around the colons of the time.
        text = string.Join(":", text.Split(':').Select(static field => field.Trim()));
        string[] parts = text.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        // Some mailers leave out the comma after the day of the week.
        if (comma < 0 && parts.Length > 0 && char.IsLetter(parts[0][0]) &&
            (GetMonth(parts[0]) == 0 || parts.Length > 1 && char.IsLetter(parts[1][0]))) {
            if (whole && !IsDayName(parts[0])) return false;
            parts = parts.Skip(1).ToArray();
        }
        if (parts.Length < 4 || parts.Length == 4 && unclosed >= 0) return false;
        if (parts.Length <= 7) parts = OrderCtimeParts(parts);
        if (!TryParseDigits(parts[0], 1, 2, out int day)) return false;
        int month = GetMonth(parts[1]);
        if (month == 0) return false;
        if (!TryParseDigits(parts[2], 2, 4, out int year)) return false;
        // Some programs fill a two-digit year up with zeros, as in "0001" for 2001.
        if (parts[2].Length == 2 || parts[2].Length == 4 && year < 100) {
            year += year < 50 ? 2000 : 1900;
        } else if (parts[2].Length == 3) {
            year += 1900;
        }
        if (!TryParseTime(parts[3], out int hour, out int minute, out int second)) return false;
        TimeSpan offset = TimeSpan.Zero;
        int next = 4;
        if (parts.Length > next && !TryParseZone(parts, ref next, out offset, out unknownZone)) return false;
        if (whole) {
            // "GMT DST" says nothing more than "GMT".
            if (next < parts.Length && parts[next].Equals("DST", StringComparison.OrdinalIgnoreCase)) next++;
            if (next < parts.Length) return false;
        }
        try {
            result = new DateTimeOffset(year, month, day, hour, minute, second, offset);
            return true;
        } catch (ArgumentOutOfRangeException) {
            return false;
        }
    }

    // C programs write "Mar  2 10:00:00 2026", and some put a zone before or after the year. The usual order is
    // "2 Mar 2026 10:00:00 zone". Anything else is returned as it is.
    private static string[] OrderCtimeParts(string[] parts) {
        if (GetMonth(parts[0]) == 0 || !TryParseDigits(parts[1], 1, 2, out _) || parts[2].IndexOf(':') < 0) return parts;
        int year = Array.FindIndex(parts, 3, static part => TryParseDigits(part, 4, 4, out _));
        if (year < 0) return parts;
        var ordered = new List<string>(parts.Length) { parts[1], parts[0], parts[year], parts[2] };
        for (int index = 3; index < parts.Length; index++) if (index != year) ordered.Add(parts[index]);
        return ordered.ToArray();
    }

    private static int GetMonth(string value) =>
        value.Length < 3 ? 0 : Array.IndexOf(Months, value.Substring(0, 3).ToLowerInvariant()) + 1;

    private static bool TryParseTime(string value, out int hour, out int minute, out int second) {
        hour = minute = second = 0;
        string[] fields = value.Split(':');
        if (fields.Length != 2 && fields.Length != 3) return false;
        if (!TryParseDigits(fields[0], 1, 2, out hour) || hour > 23) return false;
        if (!TryParseDigits(fields[1], 1, 2, out minute) || minute > 59) return false;
        if (fields.Length == 3) {
            if (!TryParseDigits(fields[2], 1, 2, out second) || second > 60) return false;
            // A leap second has no DateTimeOffset, so it is read as the second before it.
            if (second == 60) second = 59;
        }
        return true;
    }

    // Moves the index behind the parts that name the zone.
    private static bool TryParseZone(string[] parts, ref int index, out TimeSpan offset, out bool unknown) {
        offset = TimeSpan.Zero;
        unknown = false;
        string value = parts[index++].ToUpperInvariant();
        // An offset may follow the name, as in "GMT+0200" or "UTC +02:00".
        foreach (string name in new[] { "GMT", "UTC", "UT" }) {
            if (!value.StartsWith(name, StringComparison.Ordinal)) continue;
            string rest = value.Substring(name.Length);
            if (rest.Length == 0 && index < parts.Length && IsSign(parts[index][0])) rest = parts[index++];
            if (rest.Length == 0) return true;
            if (IsSign(rest[0])) value = rest;
            break;
        }
        // Some mailers leave out the plus of "+0800".
        if (TryParseDigits(value, 4, 4, out _)) value = "+" + value;
        if (IsSign(value[0])) {
            // "+0200", "+02:00" and "+2:00"; "+02" and "+2" name only the hour.
            string[] fields = value.Substring(1).Split(':');
            if (fields.Length == 1 && fields[0].Length == 4) fields = new[] { fields[0].Substring(0, 2), fields[0].Substring(2) };
            int minutes = 0;
            // DateTimeOffset, like every zone in use, stays within 14 hours of UTC.
            if (fields.Length > 2 || !TryParseDigits(fields[0], 1, 2, out int hours) ||
                fields.Length == 2 && !TryParseDigits(fields[1], 2, 2, out minutes) ||
                minutes > 59 || hours * 60 + minutes > 14 * 60) {
                unknown = true;
                return true;
            }
            offset = new TimeSpan(hours, minutes, 0);
            if (value[0] == '-') offset = -offset;
            return true;
        }
        foreach (char c in value) {
            if (!(c >= 'A' && c <= 'Z')) return false;
        }
        switch (value) {
            case "Z": break;
            // A twelve-hour time, which the general parser reads.
            case "AM":
            case "PM": return false;
            case "EDT": offset = TimeSpan.FromHours(-4); break;
            case "EST":
            case "CDT": offset = TimeSpan.FromHours(-5); break;
            case "CST":
            case "MDT": offset = TimeSpan.FromHours(-6); break;
            case "MST":
            case "PDT": offset = TimeSpan.FromHours(-7); break;
            case "PST": offset = TimeSpan.FromHours(-8); break;
            // RFC 5322 reads only names whose meaning is not known as UTC. These stand for one offset. Names that several
            // zones use, such as IST and BST, are left out.
            case "HST": offset = TimeSpan.FromHours(-10); break;
            case "AKST": offset = TimeSpan.FromHours(-9); break;
            case "AKDT": offset = TimeSpan.FromHours(-8); break;
            case "WET": break;
            case "WEST":
            case "CET":
            case "MET": offset = TimeSpan.FromHours(1); break;
            case "CEST":
            case "MEST":
            case "EET": offset = TimeSpan.FromHours(2); break;
            case "EEST": offset = TimeSpan.FromHours(3); break;
            case "HKT": offset = TimeSpan.FromHours(8); break;
            case "JST":
            case "KST": offset = TimeSpan.FromHours(9); break;
            case "AEST": offset = TimeSpan.FromHours(10); break;
            case "AEDT": offset = TimeSpan.FromHours(11); break;
            case "NZST": offset = TimeSpan.FromHours(12); break;
            case "NZDT": offset = TimeSpan.FromHours(13); break;
            // The military letters, whose sign RFC 822 had backwards, and any other zone name are
            // equivalent to -0000: the time is UTC, and the local zone is unknown.
            default: unknown = true; break;
        }
        // Older Unix systems write "MET DST" for the summer time of a zone.
        if (index < parts.Length && parts[index].Equals("DST", StringComparison.OrdinalIgnoreCase)) {
            index++;
            if (value is "WET" or "CET" or "MET" or "EET") offset += TimeSpan.FromHours(1);
        }
        return true;
    }

    private static bool IsSign(char value) => value == '+' || value == '-';

    private static bool TryParseDigits(string value, int minLength, int maxLength, out int number) {
        number = 0;
        if (value.Length < minLength || value.Length > maxLength) return false;
        foreach (char c in value) {
            if (c < '0' || c > '9') return false;
            number = number * 10 + (c - '0');
        }
        return true;
    }

    // Comments may nest and may escape a parenthesis with a backslash. Each becomes a space, so
    // "-0800(PST)" still separates. A comment that is never closed is left as it is, and so is a quoted
    // string, where a parenthesis is only a character. unclosed is where the unclosed comment starts, or -1.
    internal static string RemoveComments(string value, out int unclosed) {
        unclosed = -1;
        if (value.IndexOf('(') < 0) return value;
        var builder = new StringBuilder(value.Length);
        int depth = 0, start = 0;
        bool quotesClose = true;
        for (int i = 0; i < value.Length; i++) {
            char c = value[i];
            if (depth > 0 && c == '\\') {
                i++;
            } else if (depth == 0 && c == '"' && quotesClose) {
                int end = i + 1;
                while (end < value.Length && value[end] != '"') end += value[end] == '\\' ? 2 : 1;
                quotesClose = end < value.Length;
                if (!quotesClose) end = i;
                builder.Append(value, i, end - i + 1);
                i = end;
            } else if (c == '(') {
                if (depth == 0) {
                    builder.Append(' ');
                    start = i;
                }
                depth++;
            } else if (c == ')' && depth > 0) {
                depth--;
            } else if (depth == 0) {
                builder.Append(c);
            }
        }
        if (depth > 0) {
            unclosed = builder.Length;
            builder.Append(value, start, value.Length - start);
        }
        return builder.ToString();
    }
}
