using static OfficeIMO.Email.Store.CalendarComponentText;

namespace OfficeIMO.Email.Store;

/// <summary>A time zone that a calendar entry describes, such as <c>Z=5$DO=1$DL=3 2 1 11 1 1$ZX=25$ZN=Eastern</c>.</summary>
/// <remarks>
/// <c>Z</c> has the hours to add to reach UTC, with the minutes of a broken hour in front of them. <c>DL</c> has month, week and
/// weekday of the first and the last day with daylight saving time. It has no time of day, so 2:00 is assumed. Entries store
/// their times in UTC, so this can only change how one is shown, not when it is.
/// </remarks>
internal sealed class NsfTimeZone {
    private static readonly string[] Weekdays = { "SU", "MO", "TU", "WE", "TH", "FR", "SA" };

    private NsfTimeZone(string id, ContentLineComponent component, IcsClock clock) {
        Id = id;
        Component = component;
        Clock = clock;
    }

    internal string Id { get; }
    /// <summary>The <c>VTIMEZONE</c> with the rules.</summary>
    internal ContentLineComponent Component { get; }
    internal IcsClock Clock { get; }

    /// <summary>Reads the description, or returns null when it cannot be understood.</summary>
    internal static NsfTimeZone? Read(string? text) {
        var parts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (string part in (text ?? string.Empty).Split('$')) {
            int equals = part.IndexOf('=');
            if (equals > 0) parts[part.Substring(0, equals).Trim()] = part.Substring(equals + 1).Trim().TrimEnd(';');
        }
        if (!parts.TryGetValue("Z", out string? value) || !TryParse(value, out int zone) || Math.Abs((long)zone) > 5912) return null;
        int hours = Math.Abs(zone) % 100;
        int minutes = Math.Abs(zone) / 100;
        if (hours > 14 || minutes > 59) return null;
        int offset = -Math.Sign(zone) * (hours * 60 + minutes);
        string id = parts.TryGetValue("ZN", out string? name) ? OneLine(name).Replace('"', '\'') : string.Empty;
        if (string.IsNullOrWhiteSpace(id)) id = "Notes " + Offset(offset);

        ContentLineComponent component = IcsDocument.Create().Calendars[0].AddComponent("VTIMEZONE");
        AddText(component, "TZID", id);
        parts.TryGetValue("DO", out string? observes);
        if (observes == "1") {
            int[] days = (parts.TryGetValue("DL", out string? rule) ? rule : string.Empty)
                .Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Select(part => TryParse(part, out int number) ? number : 0).ToArray();
            if (days.Length != 6 || !AddObservance(component, "DAYLIGHT", offset, offset + 60, days, 0) ||
                !AddObservance(component, "STANDARD", offset + 60, offset, days, 3)) return null;
        } else {
            AddObservance(component, "STANDARD", offset, offset, new DateTime(1970, 1, 1), null);
        }
        return IcsCalendarZones.TryReadComponent(component, out IcsClock? clock, out _) ? new NsfTimeZone(id, component, clock!) : null;
    }

    private static bool AddObservance(ContentLineComponent zone, string name, int from, int to, int[] days, int start) {
        int month = days[start], week = days[start + 1], weekday = days[start + 2];
        if (month is < 1 or > 12 || week is not (-1 or >= 1 and <= 4) || weekday is < 1 or > 7) return false;
        DateTime first = new DateTime(1970, month, week < 0 ? DateTime.DaysInMonth(1970, month) - 6 : 1 + 7 * (week - 1));
        first = first.AddDays((weekday - 1 - (int)first.DayOfWeek + 7) % 7);
        AddObservance(zone, name, from, to, first.AddHours(2), "FREQ=YEARLY;BYMONTH=" + Format(month) + ";BYDAY=" + Format(week) + Weekdays[weekday - 1]);
        return true;
    }

    private static void AddObservance(ContentLineComponent zone, string name, int from, int to, DateTime start, string? rule) {
        ContentLineComponent observance = zone.AddComponent(name);
        observance.AddProperty("DTSTART", start.ToString("yyyyMMdd'T'HHmmss", CultureInfo.InvariantCulture));
        observance.AddProperty("TZOFFSETFROM", Offset(from));
        observance.AddProperty("TZOFFSETTO", Offset(to));
        if (rule != null) observance.AddProperty("RRULE", rule);
    }

    private static string Offset(int minutes) => (minutes < 0 ? "-" : "+") +
        (Math.Abs(minutes) / 60).ToString("00", CultureInfo.InvariantCulture) + (Math.Abs(minutes) % 60).ToString("00", CultureInfo.InvariantCulture);

    private static string Format(int value) => value.ToString(CultureInfo.InvariantCulture);

    private static bool TryParse(string text, out int value) =>
        int.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out value);
}
