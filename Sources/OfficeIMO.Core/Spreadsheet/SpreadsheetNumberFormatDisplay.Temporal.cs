using System.Globalization;
using System.Text;

namespace OfficeIMO.Spreadsheet;

internal static partial class SpreadsheetNumberFormatDisplay {
    /// <summary>
    /// Formats an already resolved calendar value without imposing a workbook date system. With <paramref name="dayZero"/>
    /// the date is January 1, 1900 and stands for the day before it, which spreadsheets show as January 0.
    /// </summary>
    internal static string? FormatDateTimeValue(DateTime date, string formatCode, double sectionValue = 0, IFormatProvider? provider = null, bool dayZero = false) {
        provider ??= CultureInfo.InvariantCulture;
        // A locale inside the format selects names and a calendar, never the decimal separator.
        string decimalSeparator = NumberFormatInfo.GetInstance(provider).NumberDecimalSeparator;
        string section = SelectNumberFormatSection(formatCode, sectionValue < 0 ? 1 : sectionValue == 0 ? 2 : 0,
            sectionValue, out _);
        var syntax = SpreadsheetNumberFormatSyntax.Parse(section);
        if (!syntax.IsValid) return null;
        provider = ResolveTemporalProvider(syntax, provider);
        if (!TryRoundTemporalTicks(date.Ticks, syntax.Tokens, out long roundedDateTicks)) return null;
        // A time that rounds up to midnight ends day zero.
        if (dayZero && roundedDateTicks / TimeSpan.TicksPerDay > date.Ticks / TimeSpan.TicksPerDay) {
            roundedDateTicks -= TimeSpan.TicksPerDay;
            dayZero = false;
        }
        try {
            date = new DateTime(roundedDateTicks, date.Kind);
        } catch (ArgumentOutOfRangeException) {
            return null;
        }
        var calendar = DateTimeFormatInfo.GetInstance(provider).Calendar;
        if (RequiresCalendarDate(syntax)
            && (date < calendar.MinSupportedDateTime || date > calendar.MaxSupportedDateTime)) return null;
        bool twelveHour = syntax.Tokens.Select((_, index) => index).Any(index =>
            TryReadMeridiem(syntax, index, out _, out _));
        bool besideDay = HasDayNumber(syntax.Tokens);
        var builder = new StringBuilder(section.Length);
        for (int index = 0; index < syntax.Tokens.Count; index++) {
            var token = syntax.Tokens[index];
            if (TryReadMeridiem(syntax, index, out string meridiem, out int lastIndex)) {
                string[] halves = meridiem.Split('/');
                builder.Append(halves[date.Hour < 12 ? 0 : 1]);
                index = lastIndex;
            } else if (token.Kind == SpreadsheetNumberFormatTokenKind.DateTimeSymbol) {
                char unit = char.ToLowerInvariant(token.Text[0]);
                int length = token.Text.Length;
                string pattern;
                switch (unit) {
                    case 'y': pattern = length <= 2 ? "yy" : "yyyy"; break;
                    case 'd' when dayZero:
                        builder.Append(length <= 2 ? new string('0', length) : date.AddDays(-1).ToString(length == 3 ? "ddd" : "dddd", provider));
                        continue;
                    case 'd': pattern = length >= 4 ? "dddd" : length == 3 ? "ddd" : length == 2 ? "dd" : "%d"; break;
                    case 'm':
                        if (length == 5) {
                            builder.Append(date.ToString("MMMM", provider)[0]);
                            continue;
                        }
                        if (length >= 3) {
                            builder.Append(FormatMonthName(date, length >= 4 ? "MMMM" : "MMM", besideDay, provider));
                            continue;
                        }
                        pattern = IsTemporalMinute(syntax.Tokens, index) ? length == 1 ? "%m" : "mm"
                            : length == 1 ? "%M" : "MM";
                        break;
                    case 'h': pattern = twelveHour ? length == 1 ? "%h" : "hh" : length == 1 ? "%H" : "HH"; break;
                    case 's': pattern = length == 1 ? "%s" : "ss"; break;
                    default: return null;
                }
                builder.Append(date.ToString(pattern, provider));
            } else if (IsFractionalSecond(syntax.Tokens, index)) {
                if (token.Text.Length > 7) return null;
                builder.Append(date.ToString(token.Text.Length == 1 ? "%f" : new string('f', token.Text.Length), provider));
            } else if (IsFractionalSecond(syntax.Tokens, index + 1)) {
                builder.Append(decimalSeparator);
            } else if (!AppendTemporalLiteral(builder, token)) {
                return null;
            }
        }
        return builder.ToString();
    }

    /// <summary>Bounds a width sample to the calendar selected by the actual value's format section.</summary>
    internal static string? FormatDateTimeSample(DateTime sample, string formatCode, double sectionValue) {
        string section = SelectNumberFormatSection(formatCode, sectionValue < 0 ? 1 : sectionValue == 0 ? 2 : 0, sectionValue, out _);
        var syntax = SpreadsheetNumberFormatSyntax.Parse(section);
        if (!syntax.IsValid) return null;
        var provider = ResolveTemporalProvider(syntax, CultureInfo.InvariantCulture);
        var calendar = DateTimeFormatInfo.GetInstance(provider).Calendar;
        if (RequiresCalendarDate(syntax)) {
            if (sample < calendar.MinSupportedDateTime) sample = calendar.MinSupportedDateTime;
            else if (sample > calendar.MaxSupportedDateTime) sample = calendar.MaxSupportedDateTime;
        }
        return FormatDateTimeValue(sample, formatCode, sectionValue);
    }

    /// <summary>
    /// Whether any section of a format shows a day, month, year or era year. Times, quoted letters and scientific
    /// notation are not dates.
    /// </summary>
    internal static bool HasCalendarDate(string? formatCode) {
        if (string.IsNullOrWhiteSpace(formatCode)) return false;
        var syntax = SpreadsheetNumberFormatSyntax.Parse(formatCode!);
        return syntax.IsValid && !string.Equals(formatCode, "General", StringComparison.OrdinalIgnoreCase) &&
            (RequiresCalendarDate(syntax) || syntax.Tokens.Where((token, index) => IsEraYear(syntax.Tokens, index)).Any());
    }

    /// <summary>Writes a year given as e, which Office shows like yyyy outside East Asian calendars, as yyyy.</summary>
    internal static string ReplaceEraYears(string formatCode) {
        if (formatCode.IndexOfAny(new[] { 'e', 'E' }) < 0) return formatCode;
        var syntax = SpreadsheetNumberFormatSyntax.Parse(formatCode);
        return !syntax.IsValid ? formatCode
            : string.Concat(syntax.Tokens.Select((token, index) => IsEraYear(syntax.Tokens, index) ? "yyyy" : token.Text));
    }

    // An e that no digit placeholder precedes and no sign follows, as in "e/m/d" but not in "0.00E+00" or "General".
    private static bool IsEraYear(IReadOnlyList<SpreadsheetNumberFormatToken> tokens, int index) =>
        IsLetterE(tokens[index]) &&
        (index == 0 || tokens[index - 1].Kind != SpreadsheetNumberFormatTokenKind.Placeholder &&
            tokens[index - 1].Kind != SpreadsheetNumberFormatTokenKind.DecimalSeparator && !IsLetter(tokens[index - 1])) &&
        (index + 1 >= tokens.Count || !IsLetter(tokens[index + 1]) && tokens[index + 1].Text is not ("+" or "-"));

    private static bool IsLetterE(SpreadsheetNumberFormatToken token) =>
        token.Kind == SpreadsheetNumberFormatTokenKind.Other && token.Text is "e" or "E";

    private static bool IsLetter(SpreadsheetNumberFormatToken token) =>
        token.Kind == SpreadsheetNumberFormatTokenKind.Other && char.IsLetter(token.Text[0]) && !IsLetterE(token);

    private static bool RequiresCalendarDate(SpreadsheetNumberFormatSyntax syntax) {
        for (int index = 0; index < syntax.Tokens.Count; index++) {
            if (TryReadMeridiem(syntax, index, out _, out int lastIndex)) { index = lastIndex; continue; }
            var token = syntax.Tokens[index];
            if (token.Kind != SpreadsheetNumberFormatTokenKind.DateTimeSymbol) continue;
            char unit = char.ToLowerInvariant(token.Text[0]);
            if (unit == 'y' || unit == 'd' || unit == 'm'
                && (token.Text.Length >= 3 || !IsTemporalMinute(syntax.Tokens, index))) return true;
        }
        return false;
    }

    private static bool HasDayNumber(IReadOnlyList<SpreadsheetNumberFormatToken> tokens) =>
        tokens.Any(static token => token.Kind == SpreadsheetNumberFormatTokenKind.DateTimeSymbol && token.Text.Length <= 2 && token.Text[0] is 'd' or 'D');

    /// <summary>Writes a month name in the form its language uses beside the number of a day, as in "5 marca" but "marzec 2026" in Polish.</summary>
    private static string FormatMonthName(DateTime date, string pattern, bool besideDay, IFormatProvider provider) {
        if (!besideDay) return date.ToString(pattern, provider);
        string text = date.ToString("d\u0001" + pattern, provider);
        return text.Substring(text.IndexOf('\u0001') + 1);
    }

    private static IFormatProvider ResolveTemporalProvider(SpreadsheetNumberFormatSyntax syntax, IFormatProvider provider) {
        foreach (var token in syntax.Tokens) {
            // [$-409] names a locale by its identifier and [$-en-US] by its name.
            // System directives such as [$-x-sysdate] keep the caller's culture.
            string? code = token.LocaleCode;
            if (string.IsNullOrEmpty(code) || code!.StartsWith("x-", StringComparison.OrdinalIgnoreCase)) continue;
            bool numeric = int.TryParse(code, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int locale);
            if (!numeric && code.IndexOf('-') < 0) continue;
            try {
                // The third byte selects a calendar, of which 1 is the Gregorian one, and the fourth the digits.
                bool gregorian = numeric && (locale >> 16 & 0xFF) == 1;
                CultureInfo culture = numeric ? CultureInfo.GetCultureInfo(gregorian ? locale & 0xFFFF : locale) : CultureInfo.GetCultureInfo(code);
                if (gregorian && culture.DateTimeFormat.Calendar is not GregorianCalendar
                    && culture.OptionalCalendars.OfType<GregorianCalendar>().FirstOrDefault() is { } calendar) {
                    culture = (CultureInfo)culture.Clone();
                    culture.DateTimeFormat.Calendar = calendar;
                }
                provider = culture;
            } catch (CultureNotFoundException) {
                // Preserve the caller's culture for unsupported system/calendar directives.
            }
        }
        return provider;
    }

    /// <summary>The month and day names a date section shows: those of its own locale, otherwise the caller's.</summary>
    internal static DateTimeFormatInfo GetTemporalFormat(string section, IFormatProvider provider) =>
        DateTimeFormatInfo.GetInstance(ResolveTemporalProvider(SpreadsheetNumberFormatSyntax.Parse(section), provider));

    /// <summary>Rounds a date to the fractional seconds a section shows, which can carry into the next day.</summary>
    internal static DateTime RoundToDisplayedTime(DateTime date, string section) =>
        TryRoundTemporalTicks(date.Ticks, SpreadsheetNumberFormatSyntax.Parse(section).Tokens, out long ticks)
            && ticks <= DateTime.MaxValue.Ticks ? new DateTime(ticks, date.Kind) : date;

    /// <summary>Recognizes actual elapsed directives, excluding quoted or escaped bracket text.</summary>
    internal static bool HasElapsedTimeToken(string formatCode) {
        var syntax = SpreadsheetNumberFormatSyntax.Parse(formatCode);
        return syntax.IsValid && syntax.Tokens.Any(token => ElapsedUnit(token) != '\0');
    }

    /// <summary>Whether a format shows seconds, whose rounding needs the time as stored rather than rounded to milliseconds.</summary>
    internal static bool HasSecondToken(string formatCode) {
        var syntax = SpreadsheetNumberFormatSyntax.Parse(formatCode);
        return syntax.IsValid && syntax.Tokens.Any(IsSecond);
    }

    private static bool IsSecond(SpreadsheetNumberFormatToken token) => ElapsedUnit(token) == 's'
        || token.Kind == SpreadsheetNumberFormatTokenKind.DateTimeSymbol && token.Text[0] is 's' or 'S';

    /// <summary>Formats Excel-style elapsed time from a serial measured in days.</summary>
    internal static bool TryFormatElapsedValue(double value, string formatCode, out string text, IFormatProvider? provider = null) {
        text = string.Empty;
        string section = SelectNumberFormatSection(formatCode, value < 0 ? 1 : value == 0 ? 2 : 0, value, out int selectedSection);
        var syntax = SpreadsheetNumberFormatSyntax.Parse(section);
        if (!syntax.IsValid || !syntax.Tokens.Any(token => ElapsedUnit(token) != '\0')) return false;
        // Resolve the nearest representable tick before splitting units. FromDays
        // truncates a floating-point tail: for example, 11 / 86400 becomes 10.9999999s.
        // Fractional-second display rounding remains controlled by the format.
        double ticks = Math.Abs(value) * TimeSpan.TicksPerDay;
        if (double.IsNaN(ticks) || double.IsInfinity(ticks) || ticks >= (double)long.MaxValue) return false;
        var duration = TimeSpan.FromTicks((long)Math.Round(ticks, MidpointRounding.AwayFromZero));
        if (!TryRoundTemporalTicks(duration.Ticks, syntax.Tokens, out long roundedDurationTicks)) return false;
        duration = TimeSpan.FromTicks(roundedDurationTicks);
        var builder = new StringBuilder(section.Length);
        if (value < 0 && selectedSection != 1) builder.Append(NumberFormatInfo.GetInstance(provider ?? CultureInfo.InvariantCulture).NegativeSign);
        for (int index = 0; index < syntax.Tokens.Count; index++) {
            var token = syntax.Tokens[index];
            char elapsedUnit = ElapsedUnit(token);
            if (elapsedUnit != '\0') {
                long ticksPerUnit = elapsedUnit == 'h' ? TimeSpan.TicksPerHour
                    : elapsedUnit == 'm' ? TimeSpan.TicksPerMinute : TimeSpan.TicksPerSecond;
                builder.Append((duration.Ticks / ticksPerUnit).ToString(
                    "D" + token.Value.Length.ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture));
            } else if (token.Kind == SpreadsheetNumberFormatTokenKind.DateTimeSymbol) {
                char unit = char.ToLowerInvariant(token.Text[0]);
                long component;
                long unitTicks = unit == 'h' ? TimeSpan.TicksPerHour : unit == 'm' ? TimeSpan.TicksPerMinute : TimeSpan.TicksPerSecond;
                // A unit the section counts in full, as in [h]:mm "of" h, shows its whole count wherever it appears.
                if (token.Text.Length <= 2 && syntax.Tokens.Any(other => ElapsedUnit(other) == unit)) component = duration.Ticks / unitTicks;
                else if (unit == 'h' && token.Text.Length <= 2) component = duration.Hours;
                else if (unit == 'm' && token.Text.Length <= 2 && (IsTemporalMinute(syntax.Tokens, index)
                    || AdjacentTemporalUnit(syntax.Tokens, index, -1) == 's')) component = duration.Minutes;
                else if (unit == 's' && token.Text.Length <= 2) component = duration.Seconds;
                else return false;
                builder.Append(component.ToString("D" + token.Text.Length.ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture));
            } else if (IsFractionalSecond(syntax.Tokens, index)) {
                if (token.Text.Length > 7) return false;
                builder.Append((duration.Ticks % TimeSpan.TicksPerSecond)
                    .ToString("D7", CultureInfo.InvariantCulture).Substring(0, token.Text.Length));
            } else if (IsFractionalSecond(syntax.Tokens, index + 1)) {
                builder.Append(NumberFormatInfo.GetInstance(provider ?? CultureInfo.InvariantCulture).NumberDecimalSeparator);
            } else if (!AppendTemporalLiteral(builder, token)) {
                return false;
            }
        }
        text = builder.ToString();
        return true;
    }

    internal static char ElapsedUnit(SpreadsheetNumberFormatToken token) {
        if (token.Kind != SpreadsheetNumberFormatTokenKind.BracketedDirective
            || token.Value.Length is < 1 or > 2) return '\0';
        char unit = char.ToLowerInvariant(token.Value[0]);
        return unit is 'h' or 'm' or 's' && (token.Value.Length == 1 || char.ToLowerInvariant(token.Value[1]) == unit) ? unit : '\0';
    }

    internal static bool IsTemporalMinute(IReadOnlyList<SpreadsheetNumberFormatToken> tokens, int index) =>
        AdjacentTemporalUnit(tokens, index, -1) == 'h' || AdjacentTemporalUnit(tokens, index, 1) == 's';

    private static char AdjacentTemporalUnit(IReadOnlyList<SpreadsheetNumberFormatToken> tokens, int index, int direction) {
        for (int adjacent = index + direction; adjacent >= 0 && adjacent < tokens.Count; adjacent += direction) {
            var token = tokens[adjacent];
            if (token.Kind == SpreadsheetNumberFormatTokenKind.DateTimeSymbol) return char.ToLowerInvariant(token.Text[0]);
            char elapsed = ElapsedUnit(token);
            if (elapsed != '\0') return elapsed;
            if (token.Kind is SpreadsheetNumberFormatTokenKind.Placeholder or SpreadsheetNumberFormatTokenKind.TextPlaceholder) return '\0';
        }
        return '\0';
    }

    internal static bool IsFractionalSecond(IReadOnlyList<SpreadsheetNumberFormatToken> tokens, int index) =>
        index >= 2 && index < tokens.Count && tokens[index].Kind == SpreadsheetNumberFormatTokenKind.Placeholder
        && tokens[index].Text.All(ch => ch == '0')
        && tokens[index - 1].Kind == SpreadsheetNumberFormatTokenKind.DecimalSeparator
        && (ElapsedUnit(tokens[index - 2]) == 's' || tokens[index - 2].Kind == SpreadsheetNumberFormatTokenKind.DateTimeSymbol
            && char.ToLowerInvariant(tokens[index - 2].Text[0]) == 's');

    // Rounding before splitting components carries a displayed fractional second into
    // the seconds, minutes, hours and calendar date instead of printing an inconsistent tail.
    private static bool TryRoundTemporalTicks(long ticks, IReadOnlyList<SpreadsheetNumberFormatToken> tokens, out long rounded) {
        rounded = ticks;
        // Seconds shown without a fraction round too, while a format that stops at minutes cuts them off.
        int precision = tokens.Any(IsSecond) ? 0 : 7;
        bool fraction = false;
        for (int index = 0; index < tokens.Count; index++) {
            if (!IsFractionalSecond(tokens, index)) continue;
            if (tokens[index].Text.Length > 7) return false;
            precision = fraction ? Math.Min(precision, tokens[index].Text.Length) : tokens[index].Text.Length;
            fraction = true;
        }
        long quantum = 1;
        for (int index = precision; index < 7; index++) quantum *= 10;
        long remainder = ticks % quantum;
        long adjustment = remainder * 2 >= quantum ? quantum - remainder : -remainder;
        if (adjustment > 0 && ticks > long.MaxValue - adjustment) return false;
        rounded = ticks + adjustment;
        return true;
    }

    private static bool AppendTemporalLiteral(StringBuilder builder, SpreadsheetNumberFormatToken token) {
        switch (token.Kind) {
            case SpreadsheetNumberFormatTokenKind.BracketedDirective: return ElapsedUnit(token) == '\0';
            case SpreadsheetNumberFormatTokenKind.Currency: builder.Append(token.Value); return true;
            case SpreadsheetNumberFormatTokenKind.Literal:
                if (token.Text[0] == '_') builder.Append(' ');
                else if (token.Text[0] != '*') builder.Append(token.Value);
                return true;
            case SpreadsheetNumberFormatTokenKind.DecimalSeparator:
            case SpreadsheetNumberFormatTokenKind.GroupSeparator:
            case SpreadsheetNumberFormatTokenKind.ScalingSeparator:
            case SpreadsheetNumberFormatTokenKind.Other:
                builder.Append(token.Text);
                return true;
            default: return false;
        }
    }

    internal static bool TryReadMeridiem(SpreadsheetNumberFormatSyntax syntax, int index, out string marker, out int lastIndex) {
        marker = string.Empty;
        lastIndex = index;
        var start = syntax.Tokens[index];
        if (start.Kind != SpreadsheetNumberFormatTokenKind.Other) return false;
        foreach (string candidate in new[] { "AM/PM", "A/P" }) {
            if (start.Position + candidate.Length > syntax.Text.Length
                || string.Compare(syntax.Text, start.Position, candidate, 0, candidate.Length, StringComparison.OrdinalIgnoreCase) != 0) continue;
            int end = start.Position + candidate.Length;
            for (int next = index; next < syntax.Tokens.Count; next++) {
                var token = syntax.Tokens[next];
                if (token.Kind is not SpreadsheetNumberFormatTokenKind.Other and not SpreadsheetNumberFormatTokenKind.DateTimeSymbol
                    || token.Position + token.Text.Length > end) break;
                if (token.Position + token.Text.Length == end) {
                    marker = syntax.Text.Substring(start.Position, candidate.Length);
                    lastIndex = next;
                    return true;
                }
            }
        }
        return false;
    }
}
