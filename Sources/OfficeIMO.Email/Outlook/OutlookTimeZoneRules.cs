namespace OfficeIMO.Email;

/// <summary>Expresses the UTC offsets of a clock as the yearly rules an Outlook time-zone definition holds.</summary>
internal static class OutlookTimeZoneRules {
    internal const string UtcKeyName = "UTC";
    // The dates of a yearly rule show within this time whether Outlook's form of it is the same.
    private const int OpenEndedYears = 10;

    internal static OutlookTimeZoneDefinition CreateUtc() {
        var result = new OutlookTimeZoneDefinition { KeyName = UtcKeyName };
        result.Rules.Add(new OutlookTimeZoneRule { EffectiveYear = 1601, Flags = 0x0002 });
        return result;
    }

    internal static bool IsUtcName(string? name) => string.Equals(name, UtcKeyName, StringComparison.OrdinalIgnoreCase) ||
        string.Equals(name, "Etc/UTC", StringComparison.OrdinalIgnoreCase);

    internal static bool IsUtc(OutlookTimeZoneDefinition? definition) => definition != null && IsUtcName(definition.KeyName) &&
        definition.Rules.All(rule => !rule.HasDaylightSaving && rule.StandardUtcOffset == TimeSpan.Zero);

    /// <summary>
    /// Creates the rules for a period. Null means that Outlook's one pair of transitions a year cannot describe the clock.
    /// </summary>
    /// <param name="clock">The clock to describe.</param>
    /// <param name="keyName">The name the definition gets.</param>
    /// <param name="earliestUtcTicks">The first instant the rules are used for.</param>
    /// <param name="latestUtcTicks">The last one, or null for a series without an end.</param>
    internal static OutlookTimeZoneDefinition? TryCreate(IcsClock clock, string keyName, long earliestUtcTicks,
        long? latestUtcTicks) {
        int firstYear = Math.Min(9998, new DateTime(IcsClock.Clamp(earliestUtcTicks)).Year);
        // After the last change the zone names itself, the rules only repeat.
        int lastYear = Math.Max(firstYear, clock.LastExplicitYear) + OpenEndedYears;
        long latest = StartOf(lastYear + 1);
        if (latestUtcTicks < latest) latest = Math.Max(earliestUtcTicks, latestUtcTicks!.Value);
        lastYear = Math.Min(9998, new DateTime(IcsClock.Clamp(latest)).Year);

        var years = new Dictionary<int, List<IcsClockChange>>();
        var result = new OutlookTimeZoneDefinition { KeyName = keyName };
        OutlookTimeZoneRule? current = null;
        for (int year = firstYear; year <= lastYear; year++) {
            if (current != null && Covers(current, year)) continue;
            OutlookTimeZoneRule? next = CreateCandidates(year).Where(rule => Covers(rule, year))
                .OrderByDescending(CountYears).FirstOrDefault();
            if (next == null) return null;
            next.EffectiveYear = (ushort)year;
            result.Rules.Add(next);
            current = next;

            int CountYears(OutlookTimeZoneRule rule) {
                int last = year;
                while (last < lastYear && Covers(rule, last + 1)) last++;
                return last;
            }
        }
        result.Rules[result.Rules.Count - 1].Flags = 0x0002;
        return result;

        // The years around a period that starts or ends within one show the rule it follows.
        IEnumerable<OutlookTimeZoneRule> CreateCandidates(int year) => new[] { year, Math.Min(9998, year + 1), Math.Max(1, year - 1) }
            .Distinct().SelectMany(value => CreateYearRules(GetChanges(value)))
            .Concat(CreateFixedRule(clock.GetOffset(Math.Max(StartOf(year), earliestUtcTicks))));

        bool Covers(OutlookTimeZoneRule rule, int year) {
            long start = Math.Max(StartOf(year), earliestUtcTicks);
            long end = Math.Min(StartOf(year + 1), latest);
            if (!OutlookTimeZoneResolver.TryConvertUtc(rule, new DateTimeOffset(start, TimeSpan.Zero), out DateTimeOffset local) ||
                local.Offset != clock.GetOffset(start)) return false;
            IcsClockChange[] expected = GetChanges(year).Where(IsInside).ToArray();
            IcsClockChange[] actual = GetRuleChanges(rule, year).Where(IsInside).OrderBy(change => change.UtcTicks).ToArray();
            return expected.SequenceEqual(actual);

            bool IsInside(IcsClockChange change) => change.UtcTicks > start && change.UtcTicks <= end;
        }

        List<IcsClockChange> GetChanges(int year) {
            if (!years.TryGetValue(year, out List<IcsClockChange>? changes))
                years.Add(year, changes = clock.GetChanges(StartOf(year), StartOf(year + 1)).ToList());
            return changes;
        }
    }

    private static IEnumerable<OutlookTimeZoneRule> CreateFixedRule(TimeSpan offset) => IsWholeMinute(offset)
        ? new[] { new OutlookTimeZoneRule { BiasMinutes = -(int)offset.TotalMinutes } }
        : Array.Empty<OutlookTimeZoneRule>();

    private static IEnumerable<OutlookTimeZoneRule> CreateYearRules(List<IcsClockChange> changes) {
        if (changes.Count != 2 || changes[0].Before != changes[1].After || changes[0].After != changes[1].Before ||
            !IsWholeMinute(changes[0].Before) || !IsWholeMinute(changes[0].After)) yield break;
        IcsClockChange daylight = changes[0].After > changes[0].Before ? changes[0] : changes[1];
        IcsClockChange standard = changes[0].After > changes[0].Before ? changes[1] : changes[0];
        int bias = -(int)standard.After.TotalMinutes;
        foreach (OutlookTimeZoneTransition daylightTransition in CreateTransitions(daylight)) {
            foreach (OutlookTimeZoneTransition standardTransition in CreateTransitions(standard)) {
                yield return new OutlookTimeZoneRule {
                    BiasMinutes = bias,
                    DaylightBiasMinutes = -(int)daylight.After.TotalMinutes - bias,
                    DaylightTransition = daylightTransition,
                    StandardTransition = standardTransition
                };
            }
        }
    }

    /// <summary>A date late in a month can be the fourth weekday or the last one.</summary>
    private static IEnumerable<OutlookTimeZoneTransition> CreateTransitions(IcsClockChange change) {
        var local = new DateTime(change.UtcTicks + change.Before.Ticks);
        if (local.Day + 7 > DateTime.DaysInMonth(local.Year, local.Month)) yield return Create(5);
        if (local.Day <= 28) yield return Create((local.Day - 1) / 7 + 1);

        OutlookTimeZoneTransition Create(int occurrence) => new OutlookTimeZoneTransition(0, (ushort)local.Month,
            (ushort)local.DayOfWeek, (ushort)occurrence, (ushort)local.Hour, (ushort)local.Minute);
    }

    private static IEnumerable<IcsClockChange> GetRuleChanges(OutlookTimeZoneRule rule, int year) {
        if (!rule.HasDaylightSaving) yield break;
        if (rule.DaylightTransition.GetDateTime(year) is DateTime daylight)
            yield return new IcsClockChange(daylight.Ticks - rule.StandardUtcOffset.Ticks, rule.StandardUtcOffset, rule.DaylightUtcOffset);
        if (rule.StandardTransition.GetDateTime(year) is DateTime standard)
            yield return new IcsClockChange(standard.Ticks - rule.DaylightUtcOffset.Ticks, rule.DaylightUtcOffset, rule.StandardUtcOffset);
    }

    private static bool IsWholeMinute(TimeSpan value) => value.Ticks % TimeSpan.TicksPerMinute == 0;

    private static long StartOf(int year) => year > 9999 ? DateTime.MaxValue.Ticks : new DateTime(year, 1, 1).Ticks;
}
