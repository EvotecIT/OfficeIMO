namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    private sealed partial class CalendarComparison {
        // A series up to this many occurrences is compared completely.
        private const int MaxOccurrences = 1000;
        // Of a longer one, the occurrences after its last explicit date are compared for this long, and then its rule and clock.
        private const int OpenEndedDays = 800;
        private const int MaxOpenEndedOccurrences = 10000;
        private const int MaxCandidates = 200000;
        private const int LastComparedYear = 2100;

        /// <summary>Whether the series goes on after the occurrences that are compared.</summary>
        private bool _isOpenEnded;

        /// <summary>When one occurrence takes place. A date has no time and no zone.</summary>
        private readonly struct OccurrenceTime : IEquatable<OccurrenceTime> {
            internal OccurrenceTime(bool isDate, long start, long end) {
                IsDate = isDate;
                Start = start;
                End = end;
            }

            internal bool IsDate { get; }
            internal long Start { get; }
            internal long End { get; }

            public bool Equals(OccurrenceTime other) => IsDate == other.IsDate && Start == other.Start && End == other.End;
            public override bool Equals(object? obj) => obj is OccurrenceTime other && Equals(other);
            public override int GetHashCode() => Start.GetHashCode();
        }

        /// <summary>Pairs every changed occurrence of the source with the one written for it, if there is one.</summary>
        private Dictionary<ContentLineComponent, ContentLineComponent?> PairOverrides() {
            var result = new Dictionary<ContentLineComponent, ContentLineComponent?>();
            Dictionary<long, ContentLineComponent> written = FindLatestOverrides(_written, _writtenZones);
            foreach (KeyValuePair<long, ContentLineComponent> pair in FindLatestOverrides(Item, _source.Zones)) {
                if (IsCanceled(pair.Value)) continue; // It takes no place, so its details do not matter.
                result.Add(pair.Value, written.TryGetValue(pair.Key, out ContentLineComponent? component) ? component : null);
            }
            return result;
        }

        private void CompareTimes() {
            foreach (ContentLineComponent component in new[] { Item.Component }.Concat(_overrides)) {
                if (HasRange(component)) Lose("RECURRENCE-ID;RANGE=THISANDFUTURE");
            }
            // Expansion gives a task without DUE the length of a date or a moment, which can be that of the series.
            if (!Item.IsEvent && _overrides.Any(component => !IsCanceled(component) && HasTaskEnd(component) != HasTaskEnd(Item.Component) &&
                (HasTaskEnd(component) || component.GetFirstProperty("DTSTART") != null))) Lose("DUE" + OfChangedOccurrence);
            if (Item.IsEvent && Item.Component.GetFirstProperty("DTSTART") == null) {
                Lose("an event without DTSTART");
                return;
            }
            if (HasFloatingTime()) Lose("a time without a time zone");
            bool isSeries = new[] { "RRULE", "RDATE", "EXDATE", "EXRULE", "RECURRENCE-ID" }
                .Any(name => Item.Component.GetFirstProperty(name) != null) || Item.Overrides.Count > 0;
            if (!Item.IsEvent && !isSeries) {
                CompareTaskTimes();
                CompareAlarms(Array.Empty<IcsOccurrence>(), Array.Empty<IcsOccurrence>());
                return;
            }

            IcsDocument source = Reduce(_source.Calendar, Item, _overrides);
            IcsDocument written = Reduce(_writtenCalendar, _written, _written.Overrides);
            _isOpenEnded = Item.Component.GetProperties("RRULE").Any(rule => rule.Value.IndexOf("COUNT", StringComparison.OrdinalIgnoreCase) < 0 &&
                rule.Value.IndexOf("UNTIL", StringComparison.OrdinalIgnoreCase) < 0);
            DateTimeOffset last = DateTimeOffset.MaxValue;
            int maximum = MaxOccurrences;
            if (_isOpenEnded) UseWindow();
            IcsOccurrenceExpansionResult expected = Expand(source, _source.Zones);
            if (expected.WasTruncated && !_isOpenEnded) {
                _isOpenEnded = true;
                UseWindow();
                expected = Expand(source, _source.Zones);
            }
            IcsOccurrenceExpansionResult actual = Expand(written, _writtenZones);
            if (expected.WasTruncated || _isOpenEnded && actual.WasTruncated) Lose(NotComparable);
            bool isRead = ReportUnread(expected.Diagnostics);
            OccurrenceTime[] expectedTimes = ReadTimes(expected.Occurrences, Item, isSource: true);
            OccurrenceTime[] actualTimes = ReadTimes(actual.Occurrences, _written, isSource: false);
            if (!HasSameTimes(expectedTimes, actualTimes, out DateTime different)) {
                if (isRead) LoseTimes("the occurrence of " + different.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
            } else {
                if (_isOpenEnded) CompareRules(last);
                CompareTimeZones();
                DropEmptySeries();
            }
            CompareAlarms(expected.Occurrences, actual.Occurrences);

            void UseWindow() {
                maximum = MaxOpenEndedOccurrences;
                last = FindLastExplicitDate().AddDays(OpenEndedDays);
            }

            IcsOccurrenceExpansionResult Expand(IcsDocument calendar, IcsCalendarZones zones) => calendar.ExpandWithZones(DateTimeOffset.MinValue, last,
                new IcsOccurrenceExpansionOptions { MaxOccurrences = maximum, MaxCandidates = MaxCandidates }, zones, CancellationToken.None);
        }

        /// <summary>A rule can give no more than the first occurrence. Without a series in Outlook, the item is not a recurring one.</summary>
        private void DropEmptySeries() {
            if (_document.Appointment is { IsRecurring: true, Recurrence: null } appointment) {
                appointment.IsRecurring = false;
                appointment.RecurrencePattern = null;
            } else if (_document.Task is { IsRecurring: true, Recurrence: null } task) {
                task.IsRecurring = false;
            }
        }

        /// <summary>Reports a difference by what caused it, or by the occurrence that shows it.</summary>
        private void LoseTimes(string fallback) {
            foreach (string cause in _source.Causes.DefaultIfEmpty(fallback)) Lose(cause);
        }

        private static bool HasTaskEnd(ContentLineComponent component) => (component.GetFirstProperty("DUE") ?? component.GetFirstProperty("DURATION")) != null;

        private static bool HasRange(ContentLineComponent component) => component.GetFirstProperty("RECURRENCE-ID")?.Parameters
            .Any(parameter => string.Equals(parameter.Name, "RANGE", StringComparison.OrdinalIgnoreCase)) == true;

        /// <summary>A time that is the same clock time everywhere becomes one instant in Outlook.</summary>
        private bool HasFloatingTime() => new[] { Item.Component }.Concat(_overrides.Where(component => !IsCanceled(component)))
            .SelectMany(component => component.Properties)
            .Any(property => property.Name.ToUpperInvariant() is "DTSTART" or "DTEND" or "DUE" && IcsTemporalValue.TryParse(property, out IcsTemporalValue value) &&
                value.Kind == IcsTemporalValueKind.FloatingDateTime);

        private static IcsDocument Reduce(IcsDocument calendar, CalendarItem item, IEnumerable<ContentLineComponent> overrides) {
            IcsDocument result = IcsDocument.Create();
            foreach (ContentLineComponent component in calendar.GetComponents("VTIMEZONE").Concat(new[] { item.Component }).Concat(overrides))
                result.Calendars[0].Components.Add(component);
            return result;
        }

        private DateTimeOffset FindLastExplicitDate() {
            DateTime last = Item.Component.GetTemporalValue("DTSTART")?.Value ?? default;
            foreach (ContentLineProperty property in Item.Component.Properties.Concat(_overrides.SelectMany(component => component.Properties))
                         .Where(property => property.Name.ToUpperInvariant() is "DTSTART" or "RECURRENCE-ID" or "EXDATE" or "RDATE")) {
                foreach (string text in property.Value.Split(',')) {
                    string start = text.Split('/')[0].Trim();
                    if (IcsTemporalValue.TryParseValue(start, start.Length == 8 ? "DATE" : null, null, out IcsTemporalValue value) && value.Value > last) last = value.Value;
                }
            }
            return last.Year > 9990 ? DateTimeOffset.MaxValue.AddDays(-OpenEndedDays) : new DateTimeOffset(last.Ticks, TimeSpan.Zero);
        }

        /// <summary>Names what the source says that could not be placed in time. Returns false when that explains any difference.</summary>
        private bool ReportUnread(IReadOnlyList<EmailDiagnostic> diagnostics) {
            bool isRead = true;
            foreach (EmailDiagnostic diagnostic in diagnostics) {
                string? name = diagnostic.Code switch {
                    "ICAL_TIMEZONE_UNRESOLVED" => "TZID",
                    "ICAL_EXRULE_UNSUPPORTED" => "EXRULE",
                    "ICAL_RECURRENCE_ID_RANGE_UNSUPPORTED" => "RECURRENCE-ID;RANGE=THISANDFUTURE",
                    "ICAL_TEMPORAL_VALUE_INVALID" => diagnostic.Location!.Substring(diagnostic.Location.LastIndexOf('/') + 1) is "EXDATE" or "RDATE" or "DURATION" or "RECURRENCE-ID"
                        ? diagnostic.Location.Substring(diagnostic.Location.LastIndexOf('/') + 1) : "an invalid date",
                    "ICAL_RDATE_TYPE_MISMATCH" => "RDATE",
                    "ICAL_RRULE_PART_UNSUPPORTED" => "RRULE",
                    _ => diagnostic.Severity == OfficeDiagnosticSeverity.Error ? "RRULE" : null
                };
                if (name == null) continue;
                Lose(name);
                isRead = false;
            }
            return isRead;
        }

        private OccurrenceTime[] ReadTimes(IReadOnlyList<IcsOccurrence> occurrences, CalendarItem item, bool isSource) {
            var wholeDays = new Dictionary<ContentLineComponent, TimeSpan?>();
            return TakePlace(occurrences, item).Select(occurrence => {
                if (occurrence.Start.Kind == IcsTemporalValueKind.Date)
                    return new OccurrenceTime(true, occurrence.Start.Value.Ticks, occurrence.End.Value.Ticks);
                // Whole days written with times are as many days each time, also when the clocks change during some of them.
                if (!wholeDays.TryGetValue(occurrence.Component, out TimeSpan? days)) {
                    if (isSource && item.IsEvent && IsAllDay(occurrence.Component, ToProperties(occurrence.Component)))
                        days = occurrence.Component.GetTemporalValue("DTEND")!.Value.Value - occurrence.Component.GetTemporalValue("DTSTART")!.Value.Value;
                    wholeDays.Add(occurrence.Component, days);
                }
                if (days.HasValue && occurrence.Start.Value.TimeOfDay == TimeSpan.Zero) {
                    // The end of an RDATE period counts instead of the length of the event.
                    DateTime end = occurrence.HasPeriodEnd ? occurrence.End.Value : occurrence.Start.Value + days.Value;
                    if (end.TimeOfDay == TimeSpan.Zero) return new OccurrenceTime(true, occurrence.Start.Value.Ticks, end.Ticks);
                }
                return new OccurrenceTime(false, occurrence.StartInstant.UtcTicks, occurrence.EndInstant.UtcTicks);
            }).OrderBy(time => time.Start).ThenBy(time => time.End).ToArray();
        }

        /// <summary>Leaves out the occurrences a series no longer has. An event that is cancelled as a whole stays.</summary>
        private static IEnumerable<IcsOccurrence> TakePlace(IReadOnlyList<IcsOccurrence> occurrences, CalendarItem item) =>
            occurrences.Where(occurrence => ReferenceEquals(occurrence.Component, item.Component) || !occurrence.IsCanceled);

        private bool HasSameTimes(OccurrenceTime[] expected, OccurrenceTime[] actual, out DateTime different) {
            different = default;
            for (int index = 0; index < Math.Max(expected.Length, actual.Length); index++) {
                if (index < expected.Length && index < actual.Length && expected[index].Equals(actual[index])) continue;
                if (Item.IsEvent && index < expected.Length && index < actual.Length && EndsWithClock(expected[index], actual[index])) {
                    _document.CalendarAdjustments |= CalendarAdjustments.SeriesEnd;
                    continue;
                }
                if (!Item.IsEvent && index < expected.Length && index < actual.Length && IsMidnightAsDate(expected[index], actual[index])) {
                    _document.CalendarAdjustments |= CalendarAdjustments.TaskTime;
                    continue;
                }
                OccurrenceTime first = index >= actual.Length || index < expected.Length && expected[index].Start <= actual[index].Start ? expected[index] : actual[index];
                different = new DateTime(first.Start);
                return false;
            }
            return true;
        }

        private static bool IsMidnightAsDate(OccurrenceTime expected, OccurrenceTime actual) => !expected.IsDate && actual.IsDate &&
            expected.Start == actual.Start && (expected.End == actual.End || expected.End == expected.Start && actual.End == actual.Start + TimeSpan.TicksPerDay);

        /// <summary>
        /// Tells whether an occurrence of a series only ends at the usual clock time, because the clocks change while it lasts.
        /// </summary>
        private bool EndsWithClock(OccurrenceTime expected, OccurrenceTime actual) {
            if (_document.Appointment?.Recurrence == null || expected.IsDate || actual.IsDate || expected.Start != actual.Start) return false;
            IcsClock? clock = Item.Component.GetTemporalValue("DTSTART") is IcsTemporalValue start ? _source.Zones.FindClock(start) : null;
            return clock != null && clock.Resolve(clock.ToLocal(expected.Start).AddTicks(expected.End - expected.Start)).UtcTicks == actual.End;
        }

        /// <summary>Compares the rules and clocks that give the occurrences after those that were compared one by one.</summary>
        private void CompareRules(DateTimeOffset last) {
            string[] expected = Item.Component.GetProperties("RRULE").Select(rule => DescribeRule(rule, Item, _source.Zones)).OrderBy(rule => rule, StringComparer.Ordinal).ToArray();
            string[] actual = _written.Component.GetProperties("RRULE").Select(rule => DescribeRule(rule, _written, _writtenZones)).OrderBy(rule => rule, StringComparer.Ordinal).ToArray();
            if (!expected.SequenceEqual(actual)) LoseTimes("RRULE");
            if (!(Item.Component.GetTemporalValue("DTSTART") is IcsTemporalValue start) || start.Kind == IcsTemporalValueKind.Date || IsAllDay(Item) ||
                !(_written.Component.GetTemporalValue("DTSTART") is IcsTemporalValue writtenStart)) return;
            IcsClock before = _source.Zones.FindClock(start) ?? IcsCalendarZones.UtcClock;
            IcsClock after = _writtenZones.FindClock(writtenStart) ?? IcsCalendarZones.UtcClock;
            long end = new DateTime(LastComparedYear, 1, 1).Ticks;
            if (last.UtcTicks < end && (before.GetOffset(last.UtcTicks) != after.GetOffset(last.UtcTicks) ||
                !before.GetChanges(last.UtcTicks, end).SequenceEqual(after.GetChanges(last.UtcTicks, end)))) Lose("VTIMEZONE");
        }

        /// <summary>Writes a rule with the parts that DTSTART implies and without those that change nothing.</summary>
        private static string DescribeRule(ContentLineProperty property, CalendarItem item, IcsCalendarZones zones) {
            IcsRecurrenceRule rule = IcsRecurrenceRule.Parse(property.Value.Trim().ToUpperInvariant());
            if (!(item.Component.GetTemporalValue("DTSTART") is IcsTemporalValue start)) return rule.ToString();
            NormalizeUntil(rule, new SeriesTime(start, zones));
            string frequency = rule.Frequency!;
            bool hasDays = rule.GetValue("BYDAY") != null || rule.GetValue("BYMONTHDAY") != null || rule.GetValue("BYYEARDAY") != null || rule.GetValue("BYWEEKNO") != null;
            if (frequency == "WEEKLY" && !hasDays) rule.SetValue("BYDAY", DayTokensForCalendar[(int)start.Value.DayOfWeek]);
            if (frequency is "MONTHLY" or "YEARLY" && !hasDays) rule.SetValue("BYMONTHDAY", start.Value.Day.ToString(CultureInfo.InvariantCulture));
            if (frequency == "YEARLY" && !hasDays && rule.GetValue("BYMONTH") == null) rule.SetValue("BYMONTH", start.Value.Month.ToString(CultureInfo.InvariantCulture));
            string? day = rule.GetValue("BYDAY");
            if (day?.Length > 2 && day.IndexOf(',') < 0 && rule.GetValue("BYSETPOS") == null && (frequency == "MONTHLY" || rule.GetValue("BYMONTH") != null)) {
                rule.SetValue("BYSETPOS", day.Substring(0, day.Length - 2).TrimStart('+'));
                rule.SetValue("BYDAY", day.Substring(day.Length - 2));
            }
            if (rule.GetValue("BYHOUR") == start.Value.Hour.ToString(CultureInfo.InvariantCulture)) rule.SetValue("BYHOUR", null);
            if (rule.GetValue("BYMINUTE") == start.Value.Minute.ToString(CultureInfo.InvariantCulture)) rule.SetValue("BYMINUTE", null);
            if (rule.GetValue("BYSECOND") == start.Value.Second.ToString(CultureInfo.InvariantCulture)) rule.SetValue("BYSECOND", null);
            if (rule.GetValue("INTERVAL") == "1") rule.SetValue("INTERVAL", null);
            // The first day of the week only matters when weeks are skipped or numbered.
            if ((frequency != "WEEKLY" || rule.Interval is null or 1) && rule.GetValue("BYWEEKNO") == null || rule.GetValue("WKST") == "MO") rule.SetValue("WKST", null);
            return string.Join(";", rule.Parts.Select(part => part.Name.ToUpperInvariant() + "=" +
                string.Join(",", part.Value.Split(',').Select(value => value.TrimStart('+', '0')).OrderBy(value => value, StringComparer.Ordinal))).OrderBy(part => part, StringComparer.Ordinal));
        }

        /// <summary>
        /// Tells whether the item still has the time zones its calendar names. An end of a series or a changed occurrence is
        /// written in the zone of the series, which is the same instant.
        /// </summary>
        private void CompareTimeZones() {
            if (!Item.IsEvent || IsAllDay(Item)) return;
            IcsTemporalValue? start = Item.Component.GetTemporalValue("DTSTART");
            IcsTemporalValue? end = Item.Component.GetTemporalValue("DTEND");
            OutlookAppointment? appointment = _stored.Appointment;
            if (HoldsZone(start, appointment?.StartTimeZone) &&
                (Item.Component.GetFirstProperty("RRULE") != null || HoldsZone(end, appointment?.EndTimeZone ?? appointment?.StartTimeZone))) return;
            Lose("VTIMEZONE");

            bool HoldsZone(IcsTemporalValue? value, OutlookTimeZoneDefinition? zone) {
                if (value?.Kind != IcsTemporalValueKind.ZonedDateTime || !(_source.Zones.FindClock(value.Value) is IcsClock clock)) return true;
                if (AsUsable(zone) == null) return false;
                long instant = clock.Resolve(value.Value.Value).UtcTicks;
                return zone!.ConvertUtc(new DateTimeOffset(instant, TimeSpan.Zero)).Offset == clock.GetOffset(instant);
            }
        }

        /// <summary>
        /// Compares the reminder of the item, and those of its changed occurrences, by when they go off. Outlook has one for each,
        /// which shows a text or plays a sound.
        /// </summary>
        private void CompareAlarms(IReadOnlyList<IcsOccurrence> expected, IReadOnlyList<IcsOccurrence> actual) {
            Dictionary<ContentLineComponent, ContentLineComponent?> overrides = PairOverrides();
            Compare(Item.Component, _written.Component, string.Empty);
            foreach (KeyValuePair<ContentLineComponent, ContentLineComponent?> pair in overrides)
                Compare(pair.Key, pair.Value ?? _written.Component, OfChangedOccurrence);

            void Compare(ContentLineComponent source, ContentLineComponent written, string suffix) {
                IcsAlarm alarm = IcsAlarm.Find(source);
                IcsAlarm kept = IcsAlarm.Find(written);
                if (alarm.IsSet != true) {
                    bool isStated = ParseBoolean(source.GetFirstProperty("X-OFFICEIMO-REMINDER-SET")?.Value) == true;
                    if (isStated != (kept.IsSet == true)) Lose((isStated ? "X-OFFICEIMO-REMINDER-SET" : "VALARM") + suffix);
                    return;
                }
                if (alarm.HasOthers) Lose("another VALARM" + suffix);
                if (kept.IsSet != true) {
                    Lose("VALARM" + suffix);
                    return;
                }
                if (alarm.Action != kept.Action) Lose("VALARM;ACTION=" + alarm.Action + suffix);
                List<IcsProperty> properties = ToProperties(source);
                foreach (IcsProperty property in alarm.Properties) {
                    if (property.Name is "ACTION" or "TRIGGER" or "UID" or "ACKNOWLEDGED" || property.Name.StartsWith("X-", StringComparison.Ordinal) ||
                        property.Name == "DESCRIPTION" && (IsUsualAlarmText(property.Value, properties) || IsUsualAlarmText(property.Value, Item.Properties))) continue;
                    Lose("VALARM/" + property.Name + suffix);
                }
                if (!GoesOffAtSameTimes(alarm, source, kept, written)) Lose("TRIGGER" + suffix);
            }

            bool GoesOffAtSameTimes(IcsAlarm alarm, ContentLineComponent source, IcsAlarm kept, ContentLineComponent written) {
                IcsClock clock = FindClock(source, _source.Zones);
                IcsClock writtenClock = FindClock(written, _writtenZones);
                (long Start, long End)[] times = ReadTimes(source, expected, _source.Zones, clock);
                (long Start, long End)[] writtenTimes = ReadTimes(written, actual, _writtenZones, writtenClock);
                if (times.Length == 0 || writtenTimes.Length == 0) return true; // The occurrences are reported.
                var known = new Dictionary<long, long>();
                foreach ((long start, long end) in writtenTimes) known[start] = kept.GetTime(start, end, writtenClock) ?? long.MinValue;
                if (ReferenceEquals(source, Item.Component)) {
                    // Occurrences that are written on their own because of their end have the reminder of the series.
                    foreach (ContentLineComponent component in _written.Overrides.Where(component => !overrides.ContainsValue(component))) {
                        foreach ((long start, long end) in ReadTimes(component, actual, _writtenZones, writtenClock))
                            known[start] = IcsAlarm.Find(component).GetTime(start, end, writtenClock) ?? long.MinValue;
                    }
                }
                if (!times.Any(time => known.ContainsKey(time.Start))) {
                    // Outlook's own whole days are read as dates, which begin at another instant.
                    return !alarm.IsAbsolute && alarm.GetTime(times[0].Start, times[0].End, clock) - times[0].Start == known[writtenTimes[0].Start] - writtenTimes[0].Start;
                }
                foreach ((long start, long end) in times) {
                    if (!known.TryGetValue(start, out long time) || alarm.GetTime(start, end, clock) == time) continue;
                    // One number of minutes serves the whole series, also when the clocks change between a reminder and its occurrence.
                    if (_document.Appointment?.Recurrence == null || !ReferenceEquals(source, Item.Component) || alarm.GetTime(start, end, IcsCalendarZones.UtcClock) != time)
                        return false;
                    _document.CalendarAdjustments |= CalendarAdjustments.ReminderTime;
                }
                if (_isOpenEnded && ReferenceEquals(source, Item.Component) && _document.Appointment?.Recurrence is OutlookRecurrence recurrence &&
                    source.GetTemporalValue("DTSTART") is IcsTemporalValue first && new SeriesTime(first, _source.Zones).HasOtherReminders(recurrence, alarm))
                    _document.CalendarAdjustments |= CalendarAdjustments.ReminderTime;
                return true;
            }

            IcsClock FindClock(ContentLineComponent component, IcsCalendarZones zones) =>
                (component.GetTemporalValue("DTSTART") ?? component.GetTemporalValue("RECURRENCE-ID") ?? component.GetTemporalValue("DUE")) is IcsTemporalValue value &&
                zones.FindClock(value) is IcsClock clock ? clock : IcsCalendarZones.UtcClock;

            (long Start, long End)[] ReadTimes(ContentLineComponent component, IReadOnlyList<IcsOccurrence> occurrences, IcsCalendarZones zones, IcsClock clock) {
                if (Item.IsEvent || occurrences.Count > 0) return occurrences.Where(occurrence => ReferenceEquals(occurrence.Component, component))
                    .Select(occurrence => (occurrence.StartInstant.UtcTicks, occurrence.EndInstant.UtcTicks)).ToArray();
                // A task can have both dates, one or none.
                long? due = GetTicks("DUE");
                long start = GetTicks("DTSTART") ?? due ?? 0;
                IcsSpan? span = due.HasValue ? null : ReadDuration(component);
                return new[] { (start, due ?? span?.GetEnd(clock, clock.ToLocal(start), start) ?? start) };

                long? GetTicks(string name) => component.GetTemporalValue(name) is IcsTemporalValue value
                    ? (zones.FindClock(value) ?? IcsCalendarZones.UtcClock).Resolve(value.Value).UtcTicks : null;
            }
        }

        /// <summary>
        /// Compares the start and due time of a task that happens once. Outlook has them as instants, of which midnight UTC is a date.
        /// </summary>
        private void CompareTaskTimes() {
            CompareTaskTime("DTSTART", ReadTaskTime(Item, _source.Zones, "DTSTART"), ReadTaskTime(_written, _writtenZones, "DTSTART"));
            CompareTaskTime("DUE", ReadTaskTime(Item, _source.Zones, "DUE") ?? ReadTaskEnd(), ReadTaskTime(_written, _writtenZones, "DUE"));

            (bool IsDate, long? Ticks)? ReadTaskTime(CalendarItem item, IcsCalendarZones zones, string name) {
                ContentLineProperty? property = item.Component.GetFirstProperty(name);
                if (property == null) return null;
                if (!IcsTemporalValue.TryParse(property, out IcsTemporalValue value)) return (false, null);
                if (value.Kind == IcsTemporalValueKind.Date) return (true, value.Value.Ticks);
                return (false, value.Kind == IcsTemporalValueKind.FloatingDateTime ? value.Value.Ticks : zones.FindClock(value)?.Resolve(value.Value).UtcTicks);
            }

            (bool IsDate, long? Ticks)? ReadTaskEnd() {
                if (Item.Component.GetFirstProperty("DURATION") == null) return null;
                if (!(Item.Component.GetTemporalValue("DTSTART") is IcsTemporalValue start) || !(ReadDuration(Item.Component) is IcsSpan span)) return (false, null);
                IcsClock clock = _source.Zones.FindClock(start) ?? IcsCalendarZones.UtcClock;
                return (start.Kind == IcsTemporalValueKind.Date, span.GetEnd(clock, start.Value, clock.Resolve(start.Value).UtcTicks));
            }

            void CompareTaskTime(string name, (bool IsDate, long? Ticks)? expected, (bool IsDate, long? Ticks)? actual) {
                ContentLineProperty? property = Item.Component.GetFirstProperty(name);
                if (property == null && expected != null) name = "DURATION";
                if (expected is { Ticks: null }) {
                    Lose(property == null ? "DURATION" : IcsTemporalValue.TryParse(property, out _) ? "TZID" : "an invalid date");
                } else if (expected?.Ticks != actual?.Ticks) {
                    Lose(name);
                } else if (expected?.IsDate != actual?.IsDate) {
                    if (expected!.Value.IsDate) Lose(name + ";VALUE=DATE");
                    else _document.CalendarAdjustments |= CalendarAdjustments.TaskTime;
                }
            }
        }
    }
}
