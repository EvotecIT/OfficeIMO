namespace OfficeIMO.Email;

/// <summary>
/// The first day of an all-day item and the day after it. Outlook stores midnight in the time zone of the item as UTC, so
/// the UTC dates are those of another day for every zone ahead of UTC.
/// </summary>
internal readonly struct OutlookAllDayDates {
    private OutlookAllDayDates(DateTime first, DateTime after, bool isCertain) {
        First = first;
        After = after;
        IsCertain = isCertain;
    }

    internal DateTime First { get; }
    internal DateTime After { get; }
    /// <summary>False when the start is not midnight in the zone the item names, or the rules of a zone are not readable. The item can then be on other days.</summary>
    internal bool IsCertain { get; }

    /// <summary>Finds the dates of an item with a start. Without a time zone the nearest midnight is the best answer.</summary>
    internal static OutlookAllDayDates? Find(DateTimeOffset? start, DateTimeOffset? end, OutlookAppointment appointment) {
        if (!start.HasValue) return null;
        OutlookTimeZoneDefinition? timeZone = AsUsable(appointment.StartTimeZone) ?? CreateDefinition(appointment.LegacyTimeZone) ??
            AsUsable(appointment.RecurrenceTimeZone);
        DateTime local = ToLocal(start.Value, timeZone, out bool isConverted);
        bool namesZone = timeZone != null || appointment.StartTimeZone != null || appointment.StartTimeZoneDefinition != null ||
            appointment.LegacyTimeZone != null || appointment.TimeZoneStructure != null ||
            appointment.RecurrenceTimeZone != null || appointment.RecurrenceTimeZoneDefinition != null;
        // Clocks that go forward at midnight skip it, and the day then starts later.
        bool isCertain = !namesZone || isConverted && (local.TimeOfDay == TimeSpan.Zero || local.TimeOfDay < TimeSpan.FromHours(12) &&
            start.Value.UtcTicks > 0 && ToLocal(start.Value.ToUniversalTime().AddTicks(-1), timeZone, out _).Date < local.Date);
        DateTime first = ToNearestDate(local);
        DateTime after = first;
        if (end.HasValue) {
            // Without a zone of its own the end is in the zone of the start.
            OutlookTimeZoneDefinition? endZone = AsUsable(appointment.EndTimeZone);
            bool namesEndZone = appointment.EndTimeZone != null || appointment.EndTimeZoneDefinition != null;
            after = ToNearestDate(ToLocal(end.Value, endZone ?? timeZone, out bool isEndConverted));
            isCertain &= namesEndZone ? endZone != null && isEndConverted : !namesZone || isEndConverted;
        }
        return new OutlookAllDayDates(first, after > first || first == DateTime.MaxValue.Date ? after : first.AddDays(1), isCertain);
    }

    private static OutlookTimeZoneDefinition? AsUsable(OutlookTimeZoneDefinition? definition) =>
        definition is { StateDecoded: true, Rules.Count: > 0 } ? definition : null;

    private static OutlookTimeZoneDefinition? CreateDefinition(OutlookTimeZoneStructure? structure) {
        if (structure is not { StateDecoded: true }) return null;
        OutlookTimeZoneRule rule = structure.Rule;
        var result = new OutlookTimeZoneDefinition();
        result.Rules.Add(new OutlookTimeZoneRule {
            BiasMinutes = rule.BiasMinutes,
            StandardBiasMinutes = rule.StandardBiasMinutes,
            DaylightBiasMinutes = rule.DaylightBiasMinutes,
            StandardTransition = rule.StandardTransition,
            DaylightTransition = rule.DaylightTransition
        });
        return result;
    }

    private static DateTime ToLocal(DateTimeOffset value, OutlookTimeZoneDefinition? timeZone, out bool isConverted) {
        isConverted = false;
        if (timeZone == null) return value.DateTime;
        try {
            DateTime local = timeZone.ConvertUtc(value).DateTime;
            isConverted = true;
            return local;
        } catch (Exception exception) when (exception is InvalidOperationException or ArgumentException) {
            return value.DateTime; // The rules do not cover this instant.
        }
    }

    private static DateTime ToNearestDate(DateTime local) =>
        local.TimeOfDay >= TimeSpan.FromHours(12) && local.Date < DateTime.MaxValue.Date ? local.Date.AddDays(1) : local.Date;
}
