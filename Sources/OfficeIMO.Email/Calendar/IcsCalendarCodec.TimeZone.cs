namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    private static readonly string[] DayTokensForCalendar = { "SU", "MO", "TU", "WE", "TH", "FR", "SA" };

    /// <summary>
    /// Finds the time zone a series repeats in. Outlook 2007 and later store a definition for it, older versions one rule, and
    /// a series made in code can just name a zone.
    /// </summary>
    private static OutlookTimeZoneDefinition? ResolveSeriesTimeZone(OutlookAppointment appointment, OutlookRecurrence recurrence,
        out string? timeZoneId) {
        string? id = string.IsNullOrWhiteSpace(recurrence.TimeZoneId) ? null : recurrence.TimeZoneId;
        OutlookTimeZoneDefinition? definition = AsUsable(appointment.RecurrenceTimeZone) ??
            (id == null || Names(appointment.TimeZoneDescription) ? CreateDefinition(appointment.LegacyTimeZone, id ?? appointment.TimeZoneDescription) : null) ??
            (id == null || Names(appointment.StartTimeZone?.KeyName) ? AsUsable(appointment.StartTimeZone) : null) ??
            FindDefinition(id, recurrence.Start) ?? CreateDefinition(appointment.LegacyTimeZone, id);
        timeZoneId = definition?.KeyName ?? id;
        return definition;

        bool Names(string? name) => string.Equals(name, id, StringComparison.OrdinalIgnoreCase);
    }

    private static OutlookTimeZoneDefinition? AsUsable(OutlookTimeZoneDefinition? definition) =>
        definition is { StateDecoded: true, Rules.Count: > 0 } && !string.IsNullOrWhiteSpace(definition.KeyName) ? definition : null;

    private static OutlookTimeZoneDefinition? CreateDefinition(OutlookTimeZoneStructure? structure, string? name) {
        if (structure is not { StateDecoded: true }) return null;
        OutlookTimeZoneRule rule = structure.Rule;
        var result = new OutlookTimeZoneDefinition { KeyName = string.IsNullOrWhiteSpace(name) ? "Outlook time zone" : name };
        result.Rules.Add(new OutlookTimeZoneRule {
            Flags = 0x0002,
            BiasMinutes = rule.BiasMinutes,
            StandardBiasMinutes = rule.StandardBiasMinutes,
            DaylightBiasMinutes = rule.DaylightBiasMinutes,
            StandardTransition = rule.StandardTransition,
            DaylightTransition = rule.DaylightTransition
        });
        return result;
    }

    private static OutlookTimeZoneDefinition? FindDefinition(string? id, DateTime start) {
        if (id == null) return null;
        if (OutlookTimeZoneRules.IsUtcName(id)) return OutlookTimeZoneRules.CreateUtc();
        return IcsSystemTimeZones.TryFind(id, out TimeZoneInfo zone)
            ? OutlookTimeZoneRules.TryCreate(IcsClock.FromSystem(zone), id, IcsClock.Clamp(start.Ticks - TimeSpan.TicksPerDay), null)
            : null;
    }

    /// <summary>Writes an instant in its own time zone, or in UTC when it has none or the clock shows that time twice.</summary>
    private static IcsTemporalValue ToEventTime(DateTimeOffset value, OutlookTimeZoneDefinition? timeZone) {
        if (AsUsable(timeZone) is OutlookTimeZoneDefinition definition && !OutlookTimeZoneRules.IsUtc(definition)) {
            try {
                DateTime local = definition.ConvertUtc(value).DateTime;
                if (definition.ResolveLocal(local) == value) return IcsTemporalValue.Zoned(local, definition.KeyName!);
            } catch (InvalidOperationException) {
                // The rules do not cover this instant.
            }
        }
        return IcsTemporalValue.Utc(value);
    }

    /// <summary>Writes the start and end of a single event. Both have to be in UTC when one of them is (RFC 5545 section 3.8.2.2).</summary>
    private static IcsTemporalValue ToEventTimes(DateTimeOffset start, DateTimeOffset? end, OutlookAppointment appointment, out IcsTemporalValue? endValue) {
        IcsTemporalValue startValue = ToEventTime(start, appointment.StartTimeZone);
        endValue = end.HasValue ? ToEventTime(end.Value, appointment.EndTimeZone ?? appointment.StartTimeZone) : (IcsTemporalValue?)null;
        if (!endValue.HasValue || startValue.Kind == endValue.Value.Kind) return startValue;
        endValue = IcsTemporalValue.Utc(end!.Value);
        return IcsTemporalValue.Utc(start);
    }

    /// <summary>Tells whether a single event is written in UTC although the appointment names another time zone.</summary>
    internal static bool LeavesOutTimeZone(OutlookAppointment appointment) =>
        appointment.Recurrence == null && appointment.IsAllDay != true && appointment.Start.HasValue &&
        (appointment.StartTimeZone != null || appointment.StartTimeZoneDefinition != null || appointment.TimeZoneStructure != null) &&
        !OutlookTimeZoneRules.IsUtc(appointment.StartTimeZone) &&
        ToEventTimes(appointment.Start.Value, appointment.End, appointment, out _).Kind == IcsTemporalValueKind.UtcDateTime;

    /// <summary>
    /// Finds the first day of a single all-day item and the day after it. Outlook stores midnight in the time zone of the item
    /// as UTC. A start that is another time there can belong to either day, so the dates are then not certain. Without a time
    /// zone the nearest midnight is the best answer.
    /// </summary>
    internal static (DateTime First, DateTime After, bool IsCertain)? FindAllDayDates(DateTimeOffset? start, DateTimeOffset? end, OutlookAppointment appointment) {
        if (!start.HasValue) return null;
        OutlookTimeZoneDefinition? timeZone = AsUsable(appointment.StartTimeZone) ?? CreateDefinition(appointment.LegacyTimeZone, null);
        DateTime local = ToLocal(start.Value, timeZone, out bool isConverted);
        bool namesZone = appointment.StartTimeZone != null || timeZone != null;
        // Clocks that go forward at midnight skip it, and the day then starts later.
        bool isCertain = !namesZone || local.TimeOfDay == TimeSpan.Zero || isConverted && local.TimeOfDay < TimeSpan.FromHours(12) &&
            start.Value.UtcTicks > 0 && ToLocal(start.Value.AddTicks(-1), timeZone, out _).Date < local.Date;
        DateTime first = ToNearestDate(local);
        DateTime after = end.HasValue ? ToNearestDate(ToLocal(end.Value, AsUsable(appointment.EndTimeZone) ?? timeZone, out _)) : first;
        return (first, after > first ? after : first.AddDays(1), isCertain);
    }

    private static DateTime ToLocal(DateTimeOffset value, OutlookTimeZoneDefinition? timeZone, out bool isConverted) {
        isConverted = false;
        if (timeZone == null) return value.DateTime;
        try {
            DateTime local = timeZone.ConvertUtc(value).DateTime;
            isConverted = true;
            return local;
        } catch (InvalidOperationException) {
            return value.DateTime; // The rules do not cover this instant.
        }
    }

    private static DateTime ToNearestDate(DateTime local) =>
        local.TimeOfDay >= TimeSpan.FromHours(12) && local.Date < DateTime.MaxValue.Date ? local.Date.AddDays(1) : local.Date;

    private static void WriteTimeZone(EmailContentLineOutput output, OutlookTimeZoneDefinition definition, int firstYear) {
        OutlookTimeZoneRule initial = definition.GetRule(firstYear);
        OutlookTimeZoneRule[] rules = new[] { initial }.Concat(definition.Rules.Where(rule =>
                rule.EffectiveYear > firstYear))
            .Distinct().OrderBy(rule => rule.EffectiveYear).ToArray();
        AppendLine(output, "BEGIN:VTIMEZONE");
        AppendText(output, "TZID", definition.KeyName);
        for (int index = 0; index < rules.Length; index++) {
            OutlookTimeZoneRule rule = rules[index];
            int ruleYear = index == 0 ? firstYear : Math.Max(1, (int)rule.EffectiveYear);
            int? nextYear = index + 1 < rules.Length ? (int?)rules[index + 1].EffectiveYear : null;
            TimeSpan first = GetYearBoundaryOffset(rule, ruleYear);
            TimeSpan previous = index == 0 ? first : GetYearBoundaryOffset(rules[index - 1], ruleYear);
            if (!rule.HasDaylightSaving || previous != first) {
                WriteObservance(output, "STANDARD", new DateTime(ruleYear, 1, 1), previous, first, null, nextYear, rule);
            }
            if (!rule.HasDaylightSaving) continue;
            DateTime? daylight = rule.DaylightTransition.GetDateTime(ruleYear);
            DateTime? standard = rule.StandardTransition.GetDateTime(ruleYear);
            if (daylight.HasValue) WriteObservance(output, "DAYLIGHT", daylight.Value,
                rule.StandardUtcOffset, rule.DaylightUtcOffset, rule.DaylightTransition, nextYear, rule);
            if (standard.HasValue) WriteObservance(output, "STANDARD", standard.Value,
                rule.DaylightUtcOffset, rule.StandardUtcOffset, rule.StandardTransition, nextYear, rule);
        }
        AppendLine(output, "END:VTIMEZONE");
    }

    /// <summary>Gets the offset on 1 January, which is daylight time in the southern hemisphere.</summary>
    private static TimeSpan GetYearBoundaryOffset(OutlookTimeZoneRule rule, int year) =>
        rule.HasDaylightSaving && rule.StandardTransition.GetDateTime(year) < rule.DaylightTransition.GetDateTime(year)
            ? rule.DaylightUtcOffset
            : rule.StandardUtcOffset;

    private static void WriteObservance(EmailContentLineOutput output, string name, DateTime start,
        TimeSpan offsetFrom, TimeSpan offsetTo, OutlookTimeZoneTransition? transition, int? nextRuleYear,
        OutlookTimeZoneRule rule) {
        AppendLine(output, string.Concat("BEGIN:", name));
        AppendLine(output, string.Concat("DTSTART:", start.ToString("yyyyMMdd'T'HHmmss",
            CultureInfo.InvariantCulture)));
        AppendLine(output, string.Concat("TZOFFSETFROM:", FormatUtcOffset(offsetFrom)));
        AppendLine(output, string.Concat("TZOFFSETTO:", FormatUtcOffset(offsetTo)));
        if (transition != null && transition.Year == 0) {
            string recurrence = string.Concat("FREQ=YEARLY;BYMONTH=",
                transition.Month.ToString(CultureInfo.InvariantCulture), ";BYDAY=",
                transition.Day == 5 ? "-1" : transition.Day.ToString(CultureInfo.InvariantCulture),
                DayTokensForCalendar[(int)transition.DayOfWeek]);
            if (nextRuleYear.HasValue && nextRuleYear.Value > 1) {
                DateTime cutoff = new DateTime(nextRuleYear.Value, 1, 1).AddSeconds(-1);
                DateTimeOffset resolved = OutlookTimeZoneResolver.Resolve(rule, cutoff).Resolve();
                recurrence += string.Concat(";UNTIL=", resolved.UtcDateTime.ToString("yyyyMMdd'T'HHmmss'Z'",
                    CultureInfo.InvariantCulture));
            }
            AppendLine(output, string.Concat("RRULE:", recurrence));
        }
        AppendLine(output, string.Concat("END:", name));
    }

    private static string FormatUtcOffset(TimeSpan value) {
        string sign = value < TimeSpan.Zero ? "-" : "+";
        TimeSpan magnitude = value.Duration();
        return string.Concat(sign, ((int)magnitude.TotalHours).ToString("00", CultureInfo.InvariantCulture),
            magnitude.Minutes.ToString("00", CultureInfo.InvariantCulture));
    }

    internal static TimeSpan ParseUtcOffset(string? value) {
        string text = value?.Trim() ?? string.Empty;
        if ((text.Length != 5 && text.Length != 7) || (text[0] != '+' && text[0] != '-'))
            throw new InvalidDataException("VTIMEZONE contains an invalid UTC offset.");
        if (!int.TryParse(text.Substring(1, 2), NumberStyles.None, CultureInfo.InvariantCulture, out int hours) ||
            !int.TryParse(text.Substring(3, 2), NumberStyles.None, CultureInfo.InvariantCulture, out int minutes) ||
            hours > 23 || minutes > 59)
            throw new InvalidDataException("VTIMEZONE contains an invalid UTC offset.");
        int seconds = 0;
        if (text.Length == 7 && (!int.TryParse(text.Substring(5, 2), NumberStyles.None,
                CultureInfo.InvariantCulture, out seconds) || seconds > 59))
            throw new InvalidDataException("VTIMEZONE contains an invalid UTC offset.");
        var offset = new TimeSpan(hours, minutes, seconds);
        return text[0] == '-' ? offset.Negate() : offset;
    }
}
