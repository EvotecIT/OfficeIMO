namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    private static void ProjectRecurrence(CalendarItem item, EmailDocument document, IcsCalendarZones zones,
        IList<EmailDiagnostic> diagnostics, string location) {
        ContentLineComponent master = item.Component;
        ContentLineProperty[] rules = master.GetProperties("RRULE").ToArray();
        if (rules.Length == 0 || master.GetFirstProperty("RECURRENCE-ID") != null) return;
        if (rules.Length != 1) {
            Report("EMAIL_ICALENDAR_RRULE_CARDINALITY_INVALID",
                "A component must contain exactly one RRULE for Outlook recurrence projection.", "another RRULE");
            return;
        }
        IcsTemporalValue? start = master.GetTemporalValue("DTSTART");
        if (!start.HasValue) {
            Report("EMAIL_ICALENDAR_RECURRENCE_START_REQUIRED", "A recurring component requires a supported DTSTART.", "RRULE");
            return;
        }
        if (master.GetFirstProperty("RDATE") != null) {
            Report("EMAIL_ICALENDAR_RDATE_UNSUPPORTED",
                "RDATE values are retained in the source calendar but are not part of Outlook recurrence projection.", "RDATE");
        }
        try {
            IcsRecurrenceRule rule = IcsRecurrenceRule.Parse(rules[0].Value);
            var series = new SeriesTime(start.Value, zones);
            NormalizeUntil(rule, series);
            var options = new OutlookRecurrenceIcsImportOptions {
                Start = start.Value.Kind == IcsTemporalValueKind.UtcDateTime
                    ? IcsTemporalValue.Zoned(DateTime.SpecifyKind(start.Value.Value, DateTimeKind.Unspecified), OutlookTimeZoneRules.UtcKeyName)
                    : start.Value,
                Duration = GetRecurrenceDuration(master, series, item.IsEvent)
            };
            AddExcludedDates(master, series, options, Report);
            if (item.IsEvent) AddExceptionComponents(item, series, options, document, Report);
            if (series.HasUnresolvedValue) {
                Report("EMAIL_ICALENDAR_RECURRENCE_TIMEZONE_REQUIRED",
                    "Recurrence limits or exceptions in another time zone cannot be projected, because the time zone of the series is not defined.",
                    "RRULE");
                return;
            }

            OutlookRecurrenceIcsImportResult result = OutlookRecurrenceIcsConverter.Import(rule, options);
            foreach (OutlookRecurrenceIcsIssue issue in result.Report.Issues) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_" + issue.Code, issue.Message,
                    issue.Severity == OfficeDiagnosticSeverity.Information
                        ? OfficeDiagnosticSeverity.Information
                        : OfficeDiagnosticSeverity.Warning, location));
            }
            if (!result.Report.IsLossless) Lose(document, "RRULE");
            if (result.Recurrence == null || !AlignWithRule(result.Recurrence, Report)) return;
            if (item.IsEvent && result.Recurrence.Start != series.Start) {
                document.Appointment!.Start = series.ToDateTimeOffset(result.Recurrence.Start);
                document.Appointment.End = series.ToDateTimeOffset(result.Recurrence.Start.Add(result.Recurrence.Duration));
            }
            // An all-day series is stored as midnight in UTC, like a single all-day item.
            if (item.IsEvent && start.Value.Kind == IcsTemporalValueKind.Date)
                result.Recurrence.TimeZoneId = OutlookTimeZoneRules.UtcKeyName;
            if (start.Value.Value.Second != 0) Lose(document, "seconds of a recurring time");
            if (item.IsEvent) {
                document.Appointment!.Recurrence = result.Recurrence;
                document.Appointment.RecurrenceType = (int)result.Recurrence.Frequency + 1;
            } else {
                document.Task!.Recurrence = result.Recurrence;
            }
        } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidDataException or FormatException or
            ArgumentException or InvalidOperationException or OverflowException) {
            Report("EMAIL_ICALENDAR_RECURRENCE_PROJECTION_INVALID", exception.Message, "RRULE");
        }

        void Report(string code, string message, string loss) {
            diagnostics.Add(new EmailDiagnostic(code, message, OfficeDiagnosticSeverity.Warning, location));
            Lose(document, loss);
        }
    }

    /// <summary>
    /// Replaces UNTIL with the date of the last occurrence it allows, which is what Outlook stores. DTSTART is always an
    /// occurrence, also when UNTIL is earlier.
    /// </summary>
    private static void NormalizeUntil(IcsRecurrenceRule rule, SeriesTime series) {
        if (rule.GetValue("COUNT") != null || !IcsDocument.TryReadUntil(rule, out IcsTemporalValue until)) return;
        if (!(series.ToLocal(until) is DateTime local)) return;
        DateTime last = local.Date;
        if (last > DateTime.MinValue && until.Kind != IcsTemporalValueKind.Date && series.IsAfter(last.Add(series.Start.TimeOfDay), until))
            last = last.AddDays(-1);
        if (last < series.Start.Date) {
            rule.SetValue("UNTIL", null);
            rule.SetValue("COUNT", "1");
        } else {
            rule.SetValue("UNTIL", last.ToString("yyyyMMdd", CultureInfo.InvariantCulture));
        }
    }

    /// <summary>
    /// DTSTART is the first occurrence even when the rule skips it, and an EXDATE or RECURRENCE-ID outside the rule changes
    /// nothing. Outlook has only the occurrences of the rule.
    /// </summary>
    private static bool AlignWithRule(OutlookRecurrence recurrence, Action<string, string, string> report) {
        DateTime first = recurrence.Start.Date;
        HashSet<DateTime> dates = OutlookRecurrenceExpander.FindBaseOccurrenceDates(recurrence,
            recurrence.DeletedOccurrenceDates.Concat(recurrence.Exceptions.Select(exception => exception.OriginalStart)).Concat(new[] { first }));
        bool startsWithRule = dates.Contains(first);
        if (!startsWithRule && !recurrence.DeletedOccurrenceDates.Contains(first)) {
            report("EMAIL_ICALENDAR_RECURRENCE_START_NOT_IN_RULE",
                "The event also takes place at DTSTART, but its RRULE does not include that date. Outlook keeps only the occurrences of the rule.",
                "DTSTART outside the RRULE");
        }
        if (!startsWithRule) {
            if (recurrence.RangeKind == OutlookRecurrenceRangeKind.OccurrenceCount && recurrence.OccurrenceCount-- <= 1 ||
                !(OutlookRecurrenceExpander.FindFirstOccurrence(recurrence) is DateTime start)) return false;
            recurrence.Start = start;
        }
        foreach (DateTime date in recurrence.DeletedOccurrenceDates.Where(date => !dates.Contains(date)).ToArray())
            recurrence.DeletedOccurrenceDates.Remove(date);
        foreach (OutlookRecurrenceException exception in recurrence.Exceptions
                     .Where(exception => !dates.Contains(exception.OriginalStart.Date)).ToArray()) {
            recurrence.Exceptions.Remove(exception);
            report("EMAIL_ICALENDAR_EXCEPTION_NOT_IN_RULE",
                "A changed occurrence does not belong to the series, so Outlook has no place for it.", "RECURRENCE-ID outside the RRULE");
        }
        return true;
    }

    private static TimeSpan GetRecurrenceDuration(ContentLineComponent component, SeriesTime series, bool isEvent) {
        IcsTemporalValue? end = component.GetTemporalValue(isEvent ? "DTEND" : "DUE");
        if (end.HasValue && series.ToLocal(end.Value) is DateTime local) return local - series.Start;
        TimeSpan? duration = IcsDurationCodec.Parse(component.GetFirstProperty("DURATION")?.Value);
        return duration ?? (series.IsDate ? TimeSpan.FromDays(1) : TimeSpan.Zero);
    }

    private static void AddExcludedDates(ContentLineComponent master, SeriesTime series, OutlookRecurrenceIcsImportOptions options,
        Action<string, string, string> report) {
        foreach (ContentLineProperty property in master.GetProperties("EXDATE")) {
            bool validParameters = IcsTemporalValue.TryGetTemporalParameters(property,
                out string? valueType, out string? timeZoneId);
            foreach (string raw in property.Value.Split(',')) {
                if (validParameters && IcsTemporalValue.TryParseValue(raw, valueType, timeZoneId, out IcsTemporalValue parsed)) {
                    if (series.FindOccurrence(parsed) is DateTime occurrence)
                        options.ExcludedDates.Add(IcsTemporalValue.Floating(occurrence));
                } else {
                    report("EMAIL_ICALENDAR_EXDATE_INVALID", "An EXDATE value could not be projected to Outlook recurrence.", "EXDATE");
                }
            }
        }
    }

    private static void AddExceptionComponents(CalendarItem item, SeriesTime series, OutlookRecurrenceIcsImportOptions options,
        EmailDocument document, Action<string, string, string> report) {
        if (item.Overrides.Count == 0) {
            if (GetUid(item.Properties) == null && item.Root.GetComponents("VEVENT")
                    .Any(component => component.GetFirstProperty("RECURRENCE-ID") != null)) {
                report("EMAIL_ICALENDAR_EXCEPTION_UID_REQUIRED",
                    "A recurring component without UID cannot safely associate recurrence exceptions; they were retained but not projected.",
                    "RECURRENCE-ID");
            }
            return;
        }
        OutlookAppointment appointment = document.Appointment!;
        string? subject = UnescapeOrNull(GetValue(item.Properties, "SUMMARY"));
        string place = Unescape(GetValue(item.Properties, "LOCATION"));
        int? busyStatus = ReadBusyStatus(item.Properties);
        foreach (ContentLineComponent component in item.Overrides) {
            ContentLineProperty recurrenceId = component.GetFirstProperty("RECURRENCE-ID")!;
            if (recurrenceId.Parameters.Any(parameter =>
                    string.Equals(parameter.Name, "RANGE", StringComparison.OrdinalIgnoreCase) &&
                    parameter.Values.Any(value => string.Equals(value, "THISANDFUTURE",
                        StringComparison.OrdinalIgnoreCase)))) {
                report("EMAIL_ICALENDAR_RECURRENCE_RANGE_UNSUPPORTED",
                    "RECURRENCE-ID;RANGE=THISANDFUTURE cannot be represented by one Outlook recurrence exception.",
                    "RECURRENCE-ID;RANGE=THISANDFUTURE");
                continue;
            }
            IcsTemporalValue? id = component.GetTemporalValue("RECURRENCE-ID");
            IcsTemporalValue? start = component.GetTemporalValue("DTSTART");
            if (!id.HasValue || !start.HasValue && component.GetFirstProperty("DTSTART") != null) {
                report("EMAIL_ICALENDAR_EXCEPTION_TIME_INVALID",
                    "A recurrence exception requires supported RECURRENCE-ID and DTSTART values.", "RECURRENCE-ID");
                continue;
            }
            if (!(series.FindOccurrence(id.Value) is DateTime original)) {
                if (!series.HasUnresolvedValue && !IsCancelled(component)) {
                    report("EMAIL_ICALENDAR_EXCEPTION_NOT_IN_RULE",
                        "A changed occurrence does not belong to the series, so Outlook has no place for it.",
                        "RECURRENCE-ID outside the RRULE");
                }
                continue;
            }
            if (IsCancelled(component)) {
                options.ExcludedDates.Add(IcsTemporalValue.Floating(original));
                continue;
            }
            // A change without DTSTART or an end keeps those of the series.
            if (!((start.HasValue ? series.ToLocal(start.Value) : original) is DateTime localStart)) continue;
            IcsTemporalValue? end = component.GetTemporalValue("DTEND");
            TimeSpan duration = IcsDurationCodec.Parse(component.GetFirstProperty("DURATION")?.Value) ??
                (start?.Kind == IcsTemporalValueKind.Date && !series.IsDate ? TimeSpan.FromDays(1) : options.Duration);
            DateTime localEnd = (end.HasValue ? series.ToLocal(end.Value) : null) ?? localStart.Add(duration);

            List<IcsProperty> properties = ToProperties(component);
            string? ownSubject = UnescapeOrNull(GetValue(properties, "SUMMARY"));
            string? ownPlace = GetProperty(properties, "LOCATION") is IcsProperty property ? Unescape(property.Value) : null;
            int? ownBusyStatus = ReadBusyStatus(properties);
            bool isDate = start.HasValue ? start.Value.Kind == IcsTemporalValueKind.Date : series.IsDate;
            IcsAlarm alarm = IcsAlarm.Find(component);
            bool hasReminder = alarm.IsSet == true;
            int? reminderDelta = hasReminder ? alarm.GetRelativeMinutes(localEnd - localStart) : null;
            options.Exceptions.Add(new OutlookRecurrenceIcsException {
                OriginalStart = IcsTemporalValue.Floating(original),
                Start = IcsTemporalValue.Floating(localStart),
                End = IcsTemporalValue.Floating(localEnd),
                Subject = string.Equals(ownSubject, subject, StringComparison.Ordinal) ? null : ownSubject,
                Location = string.Equals(ownPlace, place, StringComparison.Ordinal) ? null : ownPlace,
                BusyStatus = ownBusyStatus == busyStatus ? null : ownBusyStatus,
                IsAllDay = isDate == series.IsDate ? null : isDate,
                ReminderIsSet = hasReminder == (appointment.ReminderIsSet == true) ? null : hasReminder,
                ReminderDeltaMinutes = reminderDelta == appointment.ReminderDeltaMinutes ? null : reminderDelta
            });
        }
    }

    /// <summary>Reads the times of a series on its own clock, which is how Outlook stores them.</summary>
    private sealed class SeriesTime {
        private readonly IcsTemporalValue _start;
        private readonly IcsCalendarZones _zones;
        private readonly IcsClock? _clock;

        internal SeriesTime(IcsTemporalValue start, IcsCalendarZones zones) {
            _start = start;
            _zones = zones;
            _clock = IsDate ? IcsCalendarZones.UtcClock : zones.FindClock(start);
            Start = DateTime.SpecifyKind(start.Value, DateTimeKind.Unspecified);
        }

        internal DateTime Start { get; }
        internal bool IsDate => _start.Kind == IcsTemporalValueKind.Date;
        /// <summary>Whether a value needed a time zone that is not known.</summary>
        internal bool HasUnresolvedValue { get; private set; }

        internal DateTime? ToLocal(IcsTemporalValue value) {
            DateTime written = DateTime.SpecifyKind(value.Value, DateTimeKind.Unspecified);
            if (value.Kind == IcsTemporalValueKind.Date || value.Kind == IcsTemporalValueKind.FloatingDateTime ||
                value.Kind == _start.Kind && string.Equals(value.TimeZoneId, _start.TimeZoneId, StringComparison.OrdinalIgnoreCase)) return written;
            IcsClock? source = _zones.FindClock(value);
            if (source != null && _clock != null) return _clock.ToLocal(source.Resolve(written).UtcTicks);
            HasUnresolvedValue = true;
            return null;
        }

        /// <summary>Finds the start of the occurrence that EXDATE or RECURRENCE-ID names, or null when it names another time.</summary>
        internal DateTime? FindOccurrence(IcsTemporalValue value) {
            if (!(ToLocal(value) is DateTime local)) return null;
            DateTime expected = local.Date.Add(Start.TimeOfDay);
            if (IsDate || value.Kind == IcsTemporalValueKind.Date || local == expected) return expected;
            // An occurrence in the skipped hour is shown at another time than the one the rule gives it.
            return _clock != null && _zones.FindClock(value) is IcsClock source &&
                _clock.Resolve(expected).UtcTicks == source.Resolve(value.Value).UtcTicks ? expected : (DateTime?)null;
        }

        internal DateTimeOffset ToDateTimeOffset(DateTime local) =>
            IcsCalendarCodec.ToDateTimeOffset(local, _clock?.Resolve(local).UtcTicks ?? local.Ticks);

        internal bool IsAfter(DateTime local, IcsTemporalValue value) => _clock != null && _zones.FindClock(value) is IcsClock source
            ? _clock.Resolve(local).UtcTicks > source.Resolve(value.Value).UtcTicks
            : local > value.Value;
    }
}
