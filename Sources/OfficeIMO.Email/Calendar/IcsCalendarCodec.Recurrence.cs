namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    private static void ProjectRecurrence(CalendarItem item, EmailDocument document, IcsCalendarZones zones,
        IList<EmailDiagnostic> diagnostics, string location) {
        ContentLineComponent master = item.Component;
        ContentLineProperty[] rules = master.GetProperties("RRULE").ToArray();
        foreach (string name in new[] { "RDATE", "EXDATE" }) {
            if (master.GetFirstProperty(name) != null && (rules.Length == 0 || name == "RDATE")) Explain(document, name);
        }
        if (!item.IsEvent && item.Overrides.Count > 0) Explain(document, "RECURRENCE-ID");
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
            IcsSpan span = GetSpan(item, series);
            var options = new OutlookRecurrenceIcsImportOptions {
                Start = start.Value.Kind == IcsTemporalValueKind.UtcDateTime
                    ? IcsTemporalValue.Zoned(DateTime.SpecifyKind(start.Value.Value, DateTimeKind.Unspecified), OutlookTimeZoneRules.UtcKeyName)
                    : start.Value,
                Duration = TimeSpan.FromTicks(checked(span.Days * TimeSpan.TicksPerDay + span.ExactTicks))
            };
            AddExcludedDates(master, series, options, Report);
            if (item.IsEvent) AddExceptionComponents(item, series, span, options, document, Report);
            if (series.HasUnresolvedValue) {
                Report("EMAIL_ICALENDAR_RECURRENCE_TIMEZONE_REQUIRED",
                    "Recurrence limits or exceptions in another time zone cannot be projected, because the time zone of the series is not defined.",
                    "RRULE");
                return;
            }

            OutlookRecurrenceIcsImportResult result = OutlookRecurrenceIcsConverter.Import(rule, options);
            foreach (OfficeDiagnostic issue in result.Report.Diagnostics) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_" + issue.Code, issue.Message,
                    issue.Severity == OfficeDiagnosticSeverity.Information
                        ? OfficeDiagnosticSeverity.Information
                        : OfficeDiagnosticSeverity.Warning, location));
            }
            if (result.Report.HasLoss) Explain(document, "RRULE");
            if (result.Recurrence == null || !AlignWithRule(result.Recurrence, Report)) return;
            if (item.IsEvent && result.Recurrence.Start != series.Start) {
                document.Appointment!.Start = series.ToDateTimeOffset(result.Recurrence.Start);
                document.Appointment.End = series.ToDateTimeOffset(series.GetEnd(result.Recurrence.Start, span));
            }
            if (item.IsEvent && series.HasOtherEnds(result.Recurrence, span)) document.CalendarAdjustments |= CalendarAdjustments.SeriesEnd;
            DropUnchangedOccurrences(result.Recurrence);
            // An all-day series is stored as midnight in UTC, like a single all-day item.
            if (item.IsEvent && start.Value.Kind == IcsTemporalValueKind.Date)
                result.Recurrence.TimeZoneId = OutlookTimeZoneRules.UtcKeyName;
            if (start.Value.Value.Second != 0) Explain(document, "seconds of a recurring time");
            if (OutlookRecurrenceBinary.FindUnrepresentableExceptions(result.Recurrence).Count > 0)
                Explain(document, "a changed occurrence that is not between its neighbours");
            if (!item.IsEvent && start.Value.Kind == IcsTemporalValueKind.ZonedDateTime) Explain(document, "the time zone of a recurring task");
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
            Explain(document, loss);
        }
    }

    /// <summary>
    /// Leaves out changes that only give an occurrence the end it has in Outlook anyway. A calendar made from an Outlook series
    /// has them for occurrences during which the clocks change.
    /// </summary>
    private static void DropUnchangedOccurrences(OutlookRecurrence recurrence) {
        foreach (OutlookRecurrenceException exception in recurrence.Exceptions.Where(exception => exception.Start == exception.OriginalStart &&
                     exception.End == exception.Start.Add(recurrence.Duration) && exception.Subject == null && exception.Location == null &&
                     exception.BusyStatus == null && exception.IsAllDay == null && exception.ReminderIsSet == null && exception.ReminderDeltaMinutes == null &&
                     exception.Description == null).ToArray())
            recurrence.Exceptions.Remove(exception);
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
            // Outlook has no series without an occurrence.
            if (recurrence.RangeKind == OutlookRecurrenceRangeKind.OccurrenceCount && recurrence.OccurrenceCount-- <= 1 ||
                !(OutlookRecurrenceExpander.FindFirstOccurrence(recurrence) is DateTime start)) {
                report("EMAIL_ICALENDAR_RECURRENCE_WITHOUT_OCCURRENCE",
                    "The RRULE of the event gives no occurrence after DTSTART, so Outlook has no series for it.", "RRULE");
                return false;
            }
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

    /// <summary>Gets how long every occurrence lasts. An end gives the exact length of the first one (RFC 5545 section 3.8.5.3).</summary>
    private static IcsSpan GetSpan(CalendarItem item, SeriesTime series) {
        ContentLineComponent component = item.Component;
        IcsTemporalValue? end = component.GetTemporalValue(item.IsEvent ? "DTEND" : "DUE");
        if (end.HasValue && series.ToLocal(end.Value) is DateTime local) {
            // Whole days stay whole when the clocks change during them, also when they are written with times.
            return series.IsDate || item.IsEvent && IsAllDay(item) || end.Value.Kind == IcsTemporalValueKind.Date
                ? new IcsSpan((local.Date - series.Start.Date).Days, 0)
                : new IcsSpan(0, series.ToUtcTicks(end.Value) - series.ToUtcTicks(series.Start));
        }
        return ReadDuration(component) ?? (series.IsDate ? new IcsSpan(1, 0) : default);
    }

    private static IcsSpan? ReadDuration(ContentLineComponent component) {
        string? text = component.GetFirstProperty("DURATION")?.Value;
        return text != null && IcsSpan.TryRead(text, out IcsSpan span) ? span
            : IcsDurationCodec.Parse(text) is TimeSpan exact ? new IcsSpan(0, exact.Ticks) : (IcsSpan?)null;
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

    private static void AddExceptionComponents(CalendarItem item, SeriesTime series, IcsSpan seriesSpan, OutlookRecurrenceIcsImportOptions options,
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
        string subject = ContentLineText.Unescape(GetValue(item.Properties, "SUMMARY"));
        string place = ContentLineText.Unescape(GetValue(item.Properties, "LOCATION"));
        int? busyStatus = ReadBusyStatus(item.Properties);
        // Of several versions of one change the latest counts. One that is not of the series is reported below.
        Dictionary<long, ContentLineComponent> latest = FindLatestOverrides(item, series.Zones);
        foreach (ContentLineComponent component in item.Overrides) {
            if (GetOverrideKey(component, item, series) is long key && latest[key] != component) continue;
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
                if (!series.HasUnresolvedValue && !IsCanceled(component)) {
                    report("EMAIL_ICALENDAR_EXCEPTION_NOT_IN_RULE",
                        "A changed occurrence does not belong to the series, so Outlook has no place for it.",
                        "RECURRENCE-ID outside the RRULE");
                }
                continue;
            }
            if (IsCanceled(component)) {
                options.ExcludedDates.Add(IcsTemporalValue.Floating(original));
                continue;
            }
            // A change without DTSTART keeps the time and length of the series. With one, it has the length of any event without an end.
            if (!((start.HasValue ? series.ToLocal(start.Value) : original) is DateTime localStart)) continue;
            IcsTemporalValue? end = component.GetTemporalValue("DTEND");
            IcsSpan span = ReadDuration(component) ??
                (!start.HasValue ? seriesSpan : start.Value.Kind == IcsTemporalValueKind.Date ? new IcsSpan(1, 0) : default);
            DateTime localEnd = (end.HasValue ? series.ToLocal(end.Value) : null) ?? series.GetEnd(localStart, span);
            long startTicks = start.HasValue ? series.ToUtcTicks(start.Value) : series.ToUtcTicks(localStart);
            long endTicks = end.HasValue ? series.ToUtcTicks(end.Value) : series.GetEndTicks(localStart, span);
            // Outlook stores the clock time, which stands for the first of two instants when the clock is set back.
            if (series.IsRepeated(startTicks) || series.IsRepeated(endTicks)) Explain(document, "a changed occurrence in an hour the clock repeats");

            List<IcsProperty> properties = ToProperties(component);
            string? ownSubject = GetProperty(properties, "SUMMARY") is IcsProperty summary ? ContentLineText.Unescape(summary.Value) : null;
            string? ownPlace = GetProperty(properties, "LOCATION") is IcsProperty property ? ContentLineText.Unescape(property.Value) : null;
            // A state that is not tentative means busy, which is the default of TRANSP.
            int? ownBusyStatus = ReadBusyStatus(properties) ??
                (busyStatus.HasValue && GetProperty(properties, "STATUS") != null ? BusyBusyStatus : null);
            bool isDate = start.HasValue ? start.Value.Kind == IcsTemporalValueKind.Date : series.IsDate;
            IcsAlarm alarm = IcsAlarm.Find(component);
            bool hasReminder = alarm.IsSet == true;
            int? reminderDelta = hasReminder ? alarm.GetWholeMinutesBefore(startTicks, endTicks, (start.HasValue ? series.Zones.FindClock(start.Value) : null) ?? series.Clock) : null;
            options.Exceptions.Add(new IcsRecurrenceOverride {
                OriginalStart = IcsTemporalValue.Floating(original),
                Start = IcsTemporalValue.Floating(localStart),
                End = IcsTemporalValue.Floating(localEnd),
                Subject = string.Equals(ownSubject, subject, StringComparison.Ordinal) ? null : ownSubject,
                Location = string.Equals(ownPlace, place, StringComparison.Ordinal) ? null : ownPlace,
                BusyStatus = ownBusyStatus == busyStatus ? null : ownBusyStatus,
                IsAllDay = isDate == series.IsDate ? null : isDate,
                ReminderIsSet = hasReminder == (appointment.ReminderIsSet == true) ? null : hasReminder,
                ReminderDeltaMinutes = reminderDelta == appointment.ReminderDeltaMinutes ? null : reminderDelta,
                Description = item.IsEvent ? GetOwnDescription(properties, item) : null
            });
        }
    }

    /// <summary>
    /// Finds the changed occurrences of a series by when they were to take place. A calendar can have several versions of one
    /// change, of which the latest counts.
    /// </summary>
    private static Dictionary<long, ContentLineComponent> FindLatestOverrides(CalendarItem item, IcsCalendarZones zones) {
        var result = new Dictionary<long, ContentLineComponent>();
        if (!(item.Component.GetTemporalValue("DTSTART") is IcsTemporalValue start)) return result;
        var series = new SeriesTime(start, zones);
        foreach (ContentLineComponent component in item.Overrides) {
            if (GetOverrideKey(component, item, series) is long key && (!result.TryGetValue(key, out ContentLineComponent? existing) ||
                IcsDocument.CompareRevision(component, existing) >= 0)) result[key] = component;
        }
        return result;
    }

    /// <summary>Leaves out the versions of a change that a later one replaces.</summary>
    private static ContentLineComponent[] FindEffectiveOverrides(CalendarItem item, IcsCalendarZones zones) {
        if (item.Overrides.Count < 2 || !(item.Component.GetTemporalValue("DTSTART") is IcsTemporalValue start)) return item.Overrides.ToArray();
        var series = new SeriesTime(start, zones);
        Dictionary<long, ContentLineComponent> latest = FindLatestOverrides(item, zones);
        return item.Overrides.Where(component => !(GetOverrideKey(component, item, series) is long key) || latest[key] == component).ToArray();
    }

    private static long? GetOverrideKey(ContentLineComponent component, CalendarItem item, SeriesTime series) =>
        !(component.GetTemporalValue("RECURRENCE-ID") is IcsTemporalValue id) || !(series.FindOccurrence(id) is DateTime occurrence) ? null
            : IsAllDay(item) ? occurrence.Ticks : series.ToUtcTicks(occurrence);

    /// <summary>Reads the times of a series on its own clock, which is how Outlook stores them.</summary>
    private sealed class SeriesTime {
        private readonly IcsTemporalValue _start;
        private readonly IcsCalendarZones _zones;
        private readonly IcsClock? _clock;

        internal IcsCalendarZones Zones => _zones;
        internal IcsClock Clock => _clock ?? IcsCalendarZones.UtcClock;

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

        /// <summary>Gets the instant of a value. Without a known time zone, clock times are compared as they are.</summary>
        internal long ToUtcTicks(IcsTemporalValue value) =>
            ((value.Kind == IcsTemporalValueKind.Date ? _clock : _zones.FindClock(value)) ?? _clock)?.Resolve(value.Value).UtcTicks ?? value.Value.Ticks;

        internal long ToUtcTicks(DateTime local) => _clock?.Resolve(local).UtcTicks ?? local.Ticks;

        internal long GetEndTicks(DateTime start, IcsSpan span) => span.GetEnd(_clock ?? IcsCalendarZones.UtcClock, start, ToUtcTicks(start));

        internal DateTime GetEnd(DateTime start, IcsSpan span) => (_clock ?? IcsCalendarZones.UtcClock).ToLocal(GetEndTicks(start, span));

        /// <summary>Tells whether the clock shows an instant as a time that it also had an hour earlier.</summary>
        internal bool IsRepeated(long utcTicks) => _clock != null && _clock.Resolve(_clock.ToLocal(utcTicks)).UtcTicks != utcTicks;

        /// <summary>
        /// Tells whether some occurrences end at another time in Outlook. It stores the clock time at which every occurrence ends,
        /// and a calendar the exact length, so they differ when the clocks change during an occurrence.
        /// </summary>
        internal bool HasOtherEnds(OutlookRecurrence recurrence, IcsSpan span) => span.ExactTicks > 0 && recurrence.Duration > TimeSpan.Zero &&
            FindOtherEnds(recurrence, span, isWhole: false).Count > 0;

        /// <summary>Finds the dates of these occurrences, in the first years or in the whole series.</summary>
        internal HashSet<DateTime> FindOtherEnds(OutlookRecurrence recurrence, IcsSpan span, bool isWhole) => FindOccurrencesNearChange(recurrence, recurrence.Duration.Days + 1, 0, isWhole,
            start => ToUtcTicks(GetClockEnd(start, recurrence.Duration)) != GetEndTicks(start, span));

        /// <summary>Gets when an occurrence ends in Outlook. One that starts in the hour the clock skips begins later by that hour.</summary>
        internal DateTime GetClockEnd(DateTime start, TimeSpan duration) => (_clock?.ToLocal(ToUtcTicks(start)) ?? start).Add(duration);

        /// <summary>Tells whether some reminders come at another time in Outlook, which counts minutes, because the clocks change after them.</summary>
        internal bool HasOtherReminders(OutlookRecurrence recurrence, IcsAlarm alarm) {
            long before = GetTime(DeterministicEpoch.UtcTicks, IcsCalendarZones.UtcClock) is long time ? DeterministicEpoch.UtcTicks - time : 0;
            int days = (int)Math.Min(366, Math.Abs(before) / TimeSpan.TicksPerDay + 1);
            return FindOccurrencesNearChange(recurrence, before < 0 ? days : 0, before > 0 ? days : 0, false, start =>
                GetTime(ToUtcTicks(start), _clock!) != GetTime(ToUtcTicks(start), IcsCalendarZones.UtcClock)).Count > 0;

            long? GetTime(long start, IcsClock clock) => alarm.GetTime(start, start + recurrence.Duration.Ticks, clock);
        }

        /// <summary>Looks at the occurrences that start up to these days before and after a change of the clocks.</summary>
        private HashSet<DateTime> FindOccurrencesNearChange(OutlookRecurrence recurrence, int daysBefore, int daysAfter, bool isWhole, Func<DateTime, bool> isDifferent) {
            if (_clock == null || IsDate) return new HashSet<DateTime>();
            // Weekdays and dates meet again after 28 years. An occurrence of many days meets a change much sooner.
            daysBefore = Math.Min(366, daysBefore);
            int years = isWhole ? 200 : Math.Max(daysBefore, daysAfter) > 31 ? 2 : 28;
            if (isWhole && recurrence.EndDate == null && recurrence.OccurrenceCount is int count)
                years = (int)Math.Min(years, 1 + (long)count * Math.Max(1, recurrence.Interval) * (recurrence.Frequency == OutlookRecurrenceFrequency.Yearly ? 8 * 366 :
                    recurrence.Frequency == OutlookRecurrenceFrequency.Monthly ? 62 : 7) / 365);
            DateTime last = recurrence.EndDate ?? DateTime.MaxValue;
            if (last.Year - recurrence.Start.Year > years) last = recurrence.Start.AddYears(years);
            var dates = new List<DateTime>();
            long end = IcsClock.Clamp(ToUtcTicks(last.Date.Add(Start.TimeOfDay)) + daysBefore * TimeSpan.TicksPerDay);
            foreach (IcsClockChange change in _clock.GetChanges(ToUtcTicks(recurrence.Start), end)) {
                DateTime date = _clock.ToLocal(change.UtcTicks).Date;
                for (int day = -daysBefore; day <= daysAfter; day++) {
                    long ticks = date.Ticks + day * TimeSpan.TicksPerDay + Start.TimeOfDay.Ticks;
                    if (ticks < recurrence.Start.Ticks || ticks > DateTime.MaxValue.Ticks) continue;
                    if (isDifferent(new DateTime(ticks))) dates.Add(new DateTime(ticks));
                }
            }
            dates.RemoveAll(date => recurrence.DeletedOccurrenceDates.Contains(date.Date) ||
                recurrence.Exceptions.Any(exception => exception.OriginalStart.Date == date.Date));
            return OutlookRecurrenceExpander.FindBaseOccurrenceDates(recurrence, dates);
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
