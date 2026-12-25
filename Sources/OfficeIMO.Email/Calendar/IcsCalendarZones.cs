namespace OfficeIMO.Email;

/// <summary>
/// The time zones a calendar names. A TZID is read from the calendar's own VTIMEZONE, and from the system when the calendar
/// has none, as occurrence expansion does.
/// </summary>
internal sealed class IcsCalendarZones {
    private const long MaxCandidates = 100000;
    private const int LastCheckedYear = 2100;
    private readonly Dictionary<string, ContentLineComponent> _components =
        new Dictionary<string, ContentLineComponent>(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, IcsClock?> _clocks = new Dictionary<string, IcsClock?>(StringComparer.OrdinalIgnoreCase);

    internal IcsCalendarZones(IcsDocument calendar) {
        foreach (ContentLineComponent component in calendar.GetComponents("VTIMEZONE")) {
            string? id = GetId(component);
            if (id != null && !_components.ContainsKey(id)) _components.Add(id, component);
        }
    }

    internal static IcsClock UtcClock { get; } = IcsClock.FromSystem(TimeZoneInfo.Utc);

    /// <summary>TZID is text, so a comma in it is escaped here but not in the parameter that refers to it.</summary>
    internal static string? GetId(ContentLineComponent timeZone) {
        string? id = timeZone.GetFirstProperty("TZID")?.Value;
        return string.IsNullOrWhiteSpace(id) ? null : IcsCalendarCodec.Unescape(id);
    }

    internal IcsClock? FindClock(string? id) {
        if (string.IsNullOrWhiteSpace(id)) return null;
        if (_clocks.TryGetValue(id!, out IcsClock? clock)) return clock;
        clock = ReadClock(id!);
        _clocks.Add(id!, clock);
        return clock;
    }

    /// <summary>Finds the clock a value is written in. A floating time and a date have none.</summary>
    internal IcsClock? FindClock(IcsTemporalValue value) => value.Kind == IcsTemporalValueKind.UtcDateTime
        ? UtcClock
        : FindClock(value.TimeZoneId);

    private IcsClock? ReadClock(string id) {
        if (_components.TryGetValue(id, out ContentLineComponent? component) && TryReadComponent(component, out IcsClock? clock, out _))
            return clock;
        return IcsSystemTimeZones.TryFind(id, out TimeZoneInfo zone) ? IcsClock.FromSystem(zone) : null;
    }

    internal static bool TryReadComponent(ContentLineComponent component, out IcsClock? clock, out string? error) {
        clock = null;
        error = null;
        try {
            var budget = new IcsExpansionBudget(MaxCandidates, CancellationToken.None);
            IcsClock read = IcsClock.FromComponent(component, budget, new List<ContentLineValidationIssue>());
            // The transitions are read when they are needed. Read them now, while there is someone to tell.
            read.GetOffset(new DateTime(LastCheckedYear, 1, 1).Ticks);
            if (budget.IsExhausted) {
                error = "VTIMEZONE has too many transitions.";
                return false;
            }
            clock = read;
            return true;
        } catch (Exception exception) when (exception is InvalidDataException or FormatException or OverflowException) {
            error = exception.Message;
            return false;
        }
    }
}
