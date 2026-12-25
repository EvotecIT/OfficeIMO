namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    private static OutlookTimeZoneDefinition? ResolveEmbeddedComponentTimeZone(string text, bool isEvent,
        IList<EmailDiagnostic> diagnostics, string location, EmailDocument document) {
        try {
            IcsDocument calendar = IcsDocument.Parse(text.TrimStart('\uFEFF'));
            ContentLineComponent? master = calendar.GetComponents(isEvent ? "VEVENT" : "VTODO").FirstOrDefault();
            IcsTemporalValue? start = master?.GetTemporalValue("DTSTART");
            if (master == null || !start.HasValue) return null;
            return ResolveEmbeddedRecurrenceTimeZone(calendar, master, start.Value, diagnostics, location, document);
        } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidDataException || exception is FormatException ||
            exception is ArgumentException || exception is OverflowException) {
            ReportTimeZoneProjectionFailure(exception.Message, diagnostics, location, document);
            return null;
        }
    }

    private static OutlookTimeZoneDefinition? ResolveEmbeddedRecurrenceTimeZone(IcsDocument calendar,
        ContentLineComponent master, IcsTemporalValue start, IList<EmailDiagnostic> diagnostics,
        string location, EmailDocument document) {
        if (start.Kind != IcsTemporalValueKind.ZonedDateTime || string.IsNullOrWhiteSpace(start.TimeZoneId))
            return null;
        ContentLineComponent[] matches = calendar.GetComponents("VTIMEZONE").Where(component =>
            string.Equals(component.GetFirstProperty("TZID")?.Value, start.TimeZoneId,
                StringComparison.OrdinalIgnoreCase)).ToArray();
        if (matches.Length == 0) return null;
        if (matches.Length != 1) {
            ReportTimeZoneProjectionFailure("The recurrence TZID has more than one matching VTIMEZONE definition.",
                diagnostics, location, document);
            return null;
        }
        if (TryConvertTimeZone(matches[0], out OutlookTimeZoneDefinition? definition, out string? error,
                minimumReferenceYear: GetEarliestReferenceYear(calendar, master, start)))
            return definition;
        ReportTimeZoneProjectionFailure(error ?? "The embedded VTIMEZONE cannot be represented by Outlook rules.",
            diagnostics, location, document);
        return null;
    }

    private static void ReportTimeZoneProjectionFailure(string message, IList<EmailDiagnostic> diagnostics,
        string location, EmailDocument document) {
        diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_TIMEZONE_PROJECTION_UNSUPPORTED", message,
            OfficeDiagnosticSeverity.Warning, location));
        document.MimeSemanticProjectionIsIncomplete = true;
    }

    internal static bool TryConvertTimeZone(ContentLineComponent component,
        out OutlookTimeZoneDefinition? definition, out string? error,
        bool allowMicrosoft1601PlaceholderDates = false, int? minimumReferenceYear = null) {
        definition = null;
        error = null;
        string? timeZoneId = component.GetFirstProperty("TZID")?.Value;
        if (string.IsNullOrWhiteSpace(timeZoneId)) return Fail("VTIMEZONE requires one non-empty TZID.", out error);
        // OLM's Microsoft producer uses the first day of a transition month in 1601 as
        // a placeholder. Keep ordinary iCalendar DTSTART/RRULE consistency checks strict.
        bool allowPlaceholderDates = allowMicrosoft1601PlaceholderDates &&
            component.GetFirstProperty("X-ENTOURAGE-CFTIMEZONE") != null;
        Observance[] observances;
        try {
            observances = component.Components.Where(child =>
                    string.Equals(child.Name, "STANDARD", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(child.Name, "DAYLIGHT", StringComparison.OrdinalIgnoreCase))
                .Select(ParseObservance).ToArray();
        } catch (Exception exception) when (exception is InvalidDataException || exception is FormatException ||
            exception is ArgumentException || exception is OverflowException) {
            return Fail(exception.Message, out error);
        }
        if (observances.Length == 0) return Fail("VTIMEZONE does not contain an Outlook-representable observance.", out error);

        var result = new OutlookTimeZoneDefinition { KeyName = timeZoneId };
        int? pairedYear = null;
        if (observances.Length == 2 && observances.Count(value => value.IsDaylight) == 1 &&
            observances[0].Start.Year != observances[1].Start.Year) {
            // Apple retains the independent first dates of the current STANDARD
            // and DAYLIGHT rules. Project only complete future years of that pair;
            // the Outlook year-based model cannot describe the partial history.
            int firstCompleteYear = checked(observances.Max(value => value.Start.Year) + 1);
            if (observances.Any(value => value.Rule?.GetValue("UNTIL") != null) ||
                minimumReferenceYear == null || minimumReferenceYear < firstCompleteYear)
                return Fail("Differently dated observances require references after both rules' first complete year and no UNTIL bounds.",
                    out error);
            pairedYear = firstCompleteYear;
        }
        IGrouping<int, Observance>[] groups = observances.GroupBy(value => pairedYear ?? value.Start.Year)
            .OrderBy(value => value.Key).ToArray();
        for (int groupIndex = 0; groupIndex < groups.Length; groupIndex++) {
            IGrouping<int, Observance> group = groups[groupIndex];
            Observance[] standards = group.Where(value => !value.IsDaylight).ToArray();
            Observance[] daylights = group.Where(value => value.IsDaylight).ToArray();
            if (standards.Length != 1 || daylights.Length > 1)
                return Fail("Each VTIMEZONE rule period requires exactly one STANDARD and at most one DAYLIGHT observance.",
                    out error);
            Observance standard = standards[0];
            OutlookTimeZoneTransition standardTransition = OutlookTimeZoneRule.DisabledTransition;
            OutlookTimeZoneTransition daylightTransition = OutlookTimeZoneRule.DisabledTransition;
            TimeSpan daylightOffset = standard.OffsetTo;
            if (daylights.Length == 0) {
                if (standard.OffsetFrom != standard.OffsetTo || standard.Rule != null)
                    return Fail("A fixed-offset STANDARD observance must not declare a transition or changing offset.",
                        out error);
            } else {
                Observance daylight = daylights[0];
                bool hasUntil = standard.Rule?.GetValue("UNTIL") != null ||
                    daylight.Rule?.GetValue("UNTIL") != null;
                if (hasUntil && groupIndex == groups.Length - 1)
                    return Fail("The final VTIMEZONE rule period expires without a successor rule.", out error);
                if ((standard.Rule?.GetValue("UNTIL") == null) !=
                    (daylight.Rule?.GetValue("UNTIL") == null))
                    return Fail("Paired STANDARD and DAYLIGHT rules must use consistent UNTIL bounds.", out error);
                if (standard.OffsetFrom != daylight.OffsetTo || daylight.OffsetFrom != standard.OffsetTo)
                    return Fail("STANDARD and DAYLIGHT offsets do not form one reciprocal Outlook rule.", out error);
                if (!TryCreateTransition(standard, allowPlaceholderDates, out standardTransition, out error) ||
                    !TryCreateTransition(daylight, allowPlaceholderDates, out daylightTransition, out error)) return false;
                daylightOffset = daylight.OffsetTo;
            }
            int bias = checked(-(int)standard.OffsetTo.TotalMinutes);
            result.Rules.Add(new OutlookTimeZoneRule {
                EffectiveYear = checked((ushort)group.Key),
                BiasMinutes = bias,
                StandardBiasMinutes = 0,
                DaylightBiasMinutes = checked(-(int)daylightOffset.TotalMinutes - bias),
                StandardTransition = standardTransition,
                DaylightTransition = daylightTransition
            });
        }
        for (int index = 0; index < result.Rules.Count; index++)
            result.Rules[index].Flags = index == result.Rules.Count - 1 ? (ushort)0x0002 : (ushort)0;
        definition = result;
        return true;
    }

    private static int GetEarliestReferenceYear(IcsDocument calendar, ContentLineComponent master,
        IcsTemporalValue start) {
        int year = start.Value.Year;
        string? uid = master.GetFirstProperty("UID")?.Value;
        foreach (ContentLineComponent component in calendar.GetComponents(master.Name).Where(component =>
                     ReferenceEquals(component, master) || !string.IsNullOrWhiteSpace(uid) &&
                     string.Equals(component.GetFirstProperty("UID")?.Value, uid, StringComparison.Ordinal))) {
            foreach (string name in new[] { "DTSTART", "DTEND", "DUE", "RECURRENCE-ID", "EXDATE", "RDATE" }) {
                foreach (ContentLineProperty property in component.GetProperties(name)) {
                    if (!IcsTemporalValue.TryGetTemporalParameters(property, out string? valueType,
                        out string? timeZoneId)) continue;
                    foreach (string raw in property.Value.Split(',')) {
                        if (IcsTemporalValue.TryParseValue(raw, valueType, timeZoneId, out IcsTemporalValue value))
                            year = Math.Min(year, value.Value.Year);
                    }
                }
            }
            foreach (ContentLineProperty rule in component.GetProperties("RRULE")) {
                string? until = IcsRecurrenceRule.Parse(rule.Value).GetValue("UNTIL");
                if (until != null && IcsTemporalValue.TryParse(new ContentLineProperty("UNTIL", until),
                        out IcsTemporalValue value)) year = Math.Min(year, value.Value.Year);
            }
        }
        return year;
    }

    private static Observance ParseObservance(ContentLineComponent component) {
        IcsTemporalValue? temporal = component.GetTemporalValue("DTSTART");
        if (!temporal.HasValue || temporal.Value.Kind != IcsTemporalValueKind.FloatingDateTime)
            throw new InvalidDataException("A VTIMEZONE observance requires a floating DTSTART.");
        TimeSpan offsetFrom = ParseUtcOffset(component.GetFirstProperty("TZOFFSETFROM")?.Value);
        TimeSpan offsetTo = ParseUtcOffset(component.GetFirstProperty("TZOFFSETTO")?.Value);
        ContentLineProperty[] rules = component.GetProperties("RRULE").ToArray();
        if (rules.Length > 1) throw new InvalidDataException("A VTIMEZONE observance cannot contain multiple RRULE values.");
        return new Observance(
            string.Equals(component.Name, "DAYLIGHT", StringComparison.OrdinalIgnoreCase),
            temporal.Value.Value, offsetFrom, offsetTo,
            rules.Length == 0 ? null : IcsRecurrenceRule.Parse(rules[0].Value));
    }

    internal static TimeSpan ParseUtcOffset(string? value, bool allowSeconds = false) {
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
        if (seconds != 0 && !allowSeconds)
            throw new InvalidDataException("Outlook time-zone rules cannot represent sub-minute UTC offsets.");
        var offset = new TimeSpan(hours, minutes, seconds);
        return text[0] == '-' ? offset.Negate() : offset;
    }

    private static bool TryCreateTransition(Observance observance, bool allowPlaceholderDates,
        out OutlookTimeZoneTransition transition, out string? error) {
        transition = OutlookTimeZoneRule.DisabledTransition;
        error = null;
        if (observance.Rule == null ||
            !string.Equals(observance.Rule.Frequency, "YEARLY", StringComparison.OrdinalIgnoreCase))
            return Fail("Daylight VTIMEZONE observances require a yearly RRULE for Outlook projection.", out error);
        var allowed = new HashSet<string>(new[] { "FREQ", "BYMONTH", "BYDAY", "UNTIL", "INTERVAL",
            "BYHOUR", "BYMINUTE", "BYSECOND" },
            StringComparer.OrdinalIgnoreCase);
        if (observance.Rule.Parts.Any(part => !allowed.Contains(part.Name)))
            return Fail("The VTIMEZONE RRULE contains a part that Outlook transition rules cannot represent.", out error);
        if (!MatchesOptionalInteger(observance.Rule, "INTERVAL", 1) ||
            !MatchesOptionalInteger(observance.Rule, "BYHOUR", observance.Start.Hour) ||
            !MatchesOptionalInteger(observance.Rule, "BYMINUTE", observance.Start.Minute) ||
            !MatchesOptionalInteger(observance.Rule, "BYSECOND", observance.Start.Second))
            return Fail("The VTIMEZONE RRULE interval or time selectors differ from its yearly transition.", out error);
        if (!int.TryParse(observance.Rule.GetValue("BYMONTH"), NumberStyles.None,
                CultureInfo.InvariantCulture, out int month) || month < 1 || month > 12)
            return Fail("The VTIMEZONE RRULE requires one valid BYMONTH value.", out error);
        string byDay = observance.Rule.GetValue("BYDAY") ?? string.Empty;
        if (!TryParseOrdinalDay(byDay, out int ordinal, out DayOfWeek dayOfWeek))
            return Fail("The VTIMEZONE RRULE requires one Outlook-representable ordinal BYDAY value.", out error);
        transition = new OutlookTimeZoneTransition(0, checked((ushort)month), checked((ushort)dayOfWeek),
            checked((ushort)(ordinal == -1 ? 5 : ordinal)), checked((ushort)observance.Start.Hour),
            checked((ushort)observance.Start.Minute), checked((ushort)observance.Start.Second),
            checked((ushort)observance.Start.Millisecond));
        bool isMicrosoftPlaceholder = allowPlaceholderDates && observance.Start.Year == 1601 &&
            observance.Start.Day == 1 && observance.Start.Month == month;
        // Zimbra dates every observance 1 January 1971 and leaves the real transition to the rule.
        bool isZimbraPlaceholder = observance.Start.Date == new DateTime(1971, 1, 1);
        if (!isMicrosoftPlaceholder && !isZimbraPlaceholder && transition.GetDateTime(observance.Start.Year)?.Date != observance.Start.Date)
            return Fail("The VTIMEZONE DTSTART does not match its yearly transition rule.", out error);
        return true;
    }

    private static bool MatchesOptionalInteger(IcsRecurrenceRule rule, string name, int expected) {
        string? value = rule.GetValue(name);
        return value == null || int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture,
            out int number) && number == expected;
    }

    private static bool TryParseOrdinalDay(string value, out int ordinal, out DayOfWeek dayOfWeek) {
        ordinal = 0;
        dayOfWeek = default;
        if (value.Length < 3) return false;
        string day = value.Substring(value.Length - 2).ToUpperInvariant();
        string[] days = { "SU", "MO", "TU", "WE", "TH", "FR", "SA" };
        int dayIndex = Array.IndexOf(days, day);
        if (dayIndex < 0 || !int.TryParse(value.Substring(0, value.Length - 2),
                NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out ordinal) ||
            ordinal != -1 && (ordinal < 1 || ordinal > 4)) return false;
        dayOfWeek = (DayOfWeek)dayIndex;
        return true;
    }

    private static bool Fail(string message, out string? error) {
        error = message;
        return false;
    }

    private sealed class Observance {
        internal Observance(bool isDaylight, DateTime start, TimeSpan offsetFrom, TimeSpan offsetTo,
            IcsRecurrenceRule? rule) {
            IsDaylight = isDaylight;
            Start = start;
            OffsetFrom = offsetFrom;
            OffsetTo = offsetTo;
            Rule = rule;
        }
        internal bool IsDaylight { get; }
        internal DateTime Start { get; }
        internal TimeSpan OffsetFrom { get; }
        internal TimeSpan OffsetTo { get; }
        internal IcsRecurrenceRule? Rule { get; }
    }
}
