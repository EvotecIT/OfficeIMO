namespace OfficeIMO.Email;

public sealed partial class IcsDocument {
    /// <summary>
    /// Expands events, tasks and journal entries into the occurrences that overlap a time window, following RFC 5545.
    /// </summary>
    /// <remarks>
    /// <c>RRULE</c>, <c>RDATE</c>, <c>EXDATE</c> and <c>RECURRENCE-ID</c> components are applied. A <c>TZID</c> is
    /// resolved through the calendar's own <c>VTIMEZONE</c>, and through the system time zones when the calendar does
    /// not define it. Components that don't recur are returned once. Anything that cannot be expanded is reported in
    /// <see cref="IcsOccurrenceExpansionResult.Diagnostics"/>.
    /// </remarks>
    /// <param name="windowStart">Inclusive start of the window.</param>
    /// <param name="windowEnd">Exclusive end of the window.</param>
    /// <param name="options">Limits and interpretation settings, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the expansion.</param>
    public IcsOccurrenceExpansionResult ExpandOccurrences(DateTimeOffset windowStart, DateTimeOffset windowEnd,
        IcsOccurrenceExpansionOptions? options = null, CancellationToken cancellationToken = default) {
        options ??= new IcsOccurrenceExpansionOptions();
        if (windowEnd <= windowStart)
            throw new ArgumentException("The window must end after it starts.", nameof(windowEnd));
        if (options.FloatingTimeZone == null)
            throw new ArgumentException("FloatingTimeZone is required.", nameof(options));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxOccurrences, nameof(options.MaxOccurrences));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxCandidates, nameof(options.MaxCandidates));
        cancellationToken.ThrowIfCancellationRequested();
        return new OccurrenceExpander(windowStart.UtcTicks, windowEnd.UtcTicks, options, cancellationToken)
            .Expand(_calendars);
    }

    /// <summary>
    /// Reads a rule for expansion. Returns null when it cannot be followed; the reason is then an error in
    /// <paramref name="issues"/>. Deviations with one sensible reading are reported as warnings.
    /// </summary>
    internal static IcsRecurrenceRule? ReadExpandableRule(ContentLineComponent component,
        ContentLineProperty property, ICollection<ContentLineValidationIssue> issues) {
        ContentLineProperty effective = property;
        IcsRecurrenceRule? rule = null;
        try {
            rule = IcsRecurrenceRule.Parse(property.Value);
        } catch (FormatException) {
            // The shared validation below reports it.
        }
        if (rule != null) {
            foreach (IcsRecurrencePart part in rule.Parts.ToArray()) {
                string name = part.Name.ToUpperInvariant();
                if (name == "FREQ" || name == "COUNT" || name == "UNTIL" || name == "INTERVAL" || name == "WKST" ||
                    IsRegisteredBySelector(name)) continue;
                bool isDefault = name == "RSCALE" && string.Equals(part.Value, "GREGORIAN", StringComparison.OrdinalIgnoreCase) ||
                    name == "SKIP" && string.Equals(part.Value, "OMIT", StringComparison.OrdinalIgnoreCase);
                if (isDefault) continue;
                bool isExtension = name.StartsWith("X-", StringComparison.Ordinal);
                issues.Add(Issue("ICAL_RRULE_PART_UNSUPPORTED", isExtension
                        ? "The RRULE part " + name + " is a private extension and was ignored."
                        : "The RRULE part " + name + " is not supported, so the rule was not expanded.",
                    isExtension ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Error, component, property));
                if (!isExtension) return null;
            }
            if (component.GetTemporalValue("DTSTART")?.Kind == IcsTemporalValueKind.Date) {
                // RFC 5545 section 3.3.10 requires these parts to be ignored when DTSTART is a date.
                IcsRecurrencePart[] timeParts = rule.Parts.Where(part => part.Name.ToUpperInvariant() is
                    "BYHOUR" or "BYMINUTE" or "BYSECOND").ToArray();
                foreach (IcsRecurrencePart part in timeParts) rule.Parts.Remove(part);
                if (timeParts.Length > 0) {
                    effective = new ContentLineProperty(property.Name, rule.ToString());
                    issues.Add(Issue("ICAL_RRULE_TIME_PART_IGNORED",
                        "BYHOUR, BYMINUTE and BYSECOND were ignored because DTSTART is a date.",
                        OfficeDiagnosticSeverity.Warning, component, property));
                }
                if (rule.Frequency!.ToUpperInvariant() is "HOURLY" or "MINUTELY" or "SECONDLY") {
                    issues.Add(Issue("ICAL_RRULE_FREQUENCY_INVALID",
                        "A series that starts on a date cannot repeat more often than daily.",
                        OfficeDiagnosticSeverity.Error, component, property));
                    return null;
                }
            }
        }
        var found = new List<ContentLineValidationIssue>();
        ValidateRecurrenceRule(component, effective, found);
        bool usable = true;
        foreach (ContentLineValidationIssue issue in found) {
            // Both bounds can be applied together, and an UNTIL of another form still names a date or an instant.
            bool isReadable = issue.Code == "ICAL_RRULE_COUNT_UNTIL_CONFLICT" ||
                issue.Code == "ICAL_RRULE_UNTIL_TYPE_MISMATCH";
            usable &= isReadable;
            issues.Add(isReadable
                ? Issue(issue.Code, issue.Message, OfficeDiagnosticSeverity.Warning, component, property)
                : issue);
        }
        return usable ? rule : null;
    }

    internal static bool TryReadUntil(IcsRecurrenceRule rule, out IcsTemporalValue until) {
        until = default;
        string? value = rule.GetValue("UNTIL");
        return value != null && TryParseRecurrenceUntil(value, out until);
    }

    private sealed class OccurrenceExpander {
        // More than the largest difference between two UTC offsets, so a local bound never cuts off a UTC one.
        private const long Slack = 2 * TimeSpan.TicksPerDay;

        private readonly long _windowStart;
        private readonly long _windowEnd;
        private readonly IcsOccurrenceExpansionOptions _options;
        private readonly IcsExpansionBudget _budget;
        private readonly IcsClock _floatingClock;
        private readonly OccurrenceCollector _collector;
        private readonly List<EmailDiagnostic> _diagnostics = new List<EmailDiagnostic>();
        private readonly HashSet<(string Code, string Location)> _reported = new HashSet<(string, string)>();

        internal OccurrenceExpander(long windowStart, long windowEnd, IcsOccurrenceExpansionOptions options,
            CancellationToken cancellationToken) {
            _windowStart = windowStart;
            _windowEnd = windowEnd;
            _options = options;
            _budget = new IcsExpansionBudget(options.MaxCandidates, cancellationToken);
            _floatingClock = IcsClock.FromSystem(options.FloatingTimeZone);
            _collector = new OccurrenceCollector(options.MaxOccurrences);
        }

        internal IcsOccurrenceExpansionResult Expand(IReadOnlyList<ContentLineComponent> calendars) {
            var series = new List<Series>();
            for (int index = 0; index < calendars.Count; index++)
                series.AddRange(ReadSeries(calendars[index],
                    "VCALENDAR[" + index.ToString(CultureInfo.InvariantCulture) + "]"));
            // Plain components cost one step each, so a runaway rule must not use up the limit before them.
            foreach (Series item in series.OrderBy(value => value.IsRecurring ? 1 : 0)) {
                ExpandSeries(item);
                if (!_budget.IsExhausted) continue;
                Report("ICAL_OCCURRENCE_CANDIDATE_LIMIT",
                    "MaxCandidates was reached here, so this component and those after it are incomplete.",
                    OfficeDiagnosticSeverity.Warning, item.Location, EmailDiagnosticDisposition.Stopped,
                    nameof(IcsOccurrenceExpansionOptions.MaxCandidates), _options.MaxCandidates);
                break;
            }
            IReadOnlyList<IcsOccurrence> occurrences = _collector.ToSortedList();
            if (_collector.IsTruncated)
                Report("ICAL_OCCURRENCE_LIMIT", "MaxOccurrences was reached, so later occurrences were left out.",
                    OfficeDiagnosticSeverity.Warning, "VCALENDAR", EmailDiagnosticDisposition.Stopped,
                    nameof(IcsOccurrenceExpansionOptions.MaxOccurrences), _options.MaxOccurrences);
            return new IcsOccurrenceExpansionResult(occurrences, _diagnostics.AsReadOnly(), _budget.Used,
                _budget.IsExhausted || _collector.IsTruncated);
        }

        /// <summary>Groups a calendar's components by kind and UID, keeping the latest revision of each.</summary>
        private IEnumerable<Series> ReadSeries(ContentLineComponent calendar, string calendarLocation) {
            var clocks = new ClockSource(this, calendar, calendarLocation);
            var result = new List<Series>();
            var byIdentity = new Dictionary<(string Name, string Uid), Series>();
            for (int index = 0; index < calendar.Components.Count; index++) {
                _budget.ThrowIfCancelled();
                ContentLineComponent component = calendar.Components[index];
                string name = component.Name.ToUpperInvariant();
                if (name != "VEVENT" && name != "VTODO" && name != "VJOURNAL") continue;
                string location = calendarLocation + "/" + name + "[" +
                    index.ToString(CultureInfo.InvariantCulture) + "]";
                string? uid = component.GetFirstProperty("UID")?.Value;
                Series? series = null;
                if (!string.IsNullOrWhiteSpace(uid)) byIdentity.TryGetValue((name, uid!), out series);
                if (series == null) {
                    series = new Series(clocks, location);
                    result.Add(series);
                    if (!string.IsNullOrWhiteSpace(uid)) byIdentity.Add((name, uid!), series);
                }
                var located = new LocatedComponent(component, location);
                if (component.GetFirstProperty("RECURRENCE-ID") != null) {
                    series.Overrides.Add(located);
                } else if (series.Master == null) {
                    series.SetMaster(located);
                } else {
                    LocatedComponent superseded = series.Master;
                    if (CompareRevision(component, series.Master.Component) >= 0) series.SetMaster(located);
                    else superseded = located;
                    Report("ICAL_COMPONENT_UID_DUPLICATE",
                        "Another component with the same UID is a later revision, so this one was not expanded.",
                        OfficeDiagnosticSeverity.Warning, superseded.Location, EmailDiagnosticDisposition.Skipped);
                }
            }
            return result;
        }

        private static int CompareRevision(ContentLineComponent left, ContentLineComponent right) {
            int comparison = ReadSequence(left).CompareTo(ReadSequence(right));
            return comparison != 0 ? comparison : ReadStamp(left).CompareTo(ReadStamp(right));

            static int ReadSequence(ContentLineComponent component) => int.TryParse(
                component.GetFirstProperty("SEQUENCE")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture,
                out int value) ? value : 0;
            static DateTime ReadStamp(ContentLineComponent component) =>
                component.GetTemporalValue("DTSTAMP")?.Value ?? DateTime.MinValue;
        }

        private void ExpandSeries(Series series) {
            Schedule? main = series.Master == null ? null : ReadSchedule(series, series.Master);
            var replaced = new HashSet<long>();
            List<FutureChange> changes = ReadOverrides(series, main, replaced);
            if (main == null || _budget.IsExhausted) return;
            Schedule master = main;

            ContentLineComponent component = master.Source.Component;
            var excluded = new HashSet<long>();
            var excludedDates = new HashSet<DateTime>();
            ReadExceptionDates(series, master, excluded, excludedDates);
            var seen = new HashSet<long>();

            // A period can give any occurrence its own end, DTSTART included, so all of them are read first.
            var periodEnds = new Dictionary<long, long>();
            long longest = master.Span.LongestTicks;
            var dates = new List<RecurrenceDate>();
            foreach (ContentLineProperty property in component.GetProperties("RDATE"))
                ReadRecurrenceDates(property);
            // A change to later occurrences can move them, and a long occurrence can reach into the window.
            long earlier = 0;
            long later = 0;
            foreach (FutureChange change in changes) {
                longest = Math.Max(longest, change.Schedule.Span.LongestTicks);
                earlier = Math.Max(earlier, Slack - change.LocalShift);
                later = Math.Max(later, Slack + change.LocalShift);
            }
            Add(master.Start, master.StartLocal, master.StartInstant, null);
            foreach (RecurrenceDate date in dates)
                Add(date.Value, date.Value.Value, date.Instant, date.Clock);
            if (component.GetFirstProperty("EXRULE") != null)
                Report("ICAL_EXRULE_UNSUPPORTED",
                    "EXRULE was removed from iCalendar and is not applied, so excluded occurrences may be present.",
                    OfficeDiagnosticSeverity.Warning, master.Source.Location + "/EXRULE");
            foreach (ContentLineProperty property in component.GetProperties("RRULE")) {
                if (!_budget.TrySpend()) return;
                var issues = new List<ContentLineValidationIssue>();
                IcsRecurrenceRule? rule = ReadExpandableRule(component, property, issues);
                foreach (ContentLineValidationIssue issue in issues)
                    Report(issue.Code, issue.Message, issue.Severity, master.Source.Location + "/RRULE",
                        rule == null ? EmailDiagnosticDisposition.Skipped : EmailDiagnosticDisposition.Recovered);
                if (rule != null) ExpandRule(rule);
            }
            return;

            void ExpandRule(IcsRecurrenceRule rule) {
                var pattern = new IcsRecurrencePattern(rule, master.StartLocal);
                // DTSTART counts as the first occurrence, unless it is left out.
                bool omitsStart = IsOmitted(master.Start, master.StartInstant);
                int count = omitsStart ? 0 : 1;
                if (count >= pattern.Count) return;
                long lastInstant = long.MaxValue;
                DateTime lastDate = DateTime.MaxValue;
                if (TryReadUntil(rule, out IcsTemporalValue until)) {
                    if (until.Kind == IcsTemporalValueKind.Date) lastDate = until.Value;
                    else if (master.Start.Kind == IcsTemporalValueKind.Date)
                        lastDate = until.Kind == IcsTemporalValueKind.UtcDateTime
                            ? master.Clock.ToLocal(until.Value.Ticks).Date
                            : until.Value.Date;
                    else if (until.Kind == IcsTemporalValueKind.UtcDateTime) lastInstant = until.Value.Ticks;
                    else lastInstant = master.Clock.Resolve(until.Value).UtcTicks;
                }

                long before = AddBounded(_windowEnd, earlier);
                var firstLocal = new DateTime(IcsClock.Clamp(_windowStart - Slack - longest - later));
                var beforeLocal = new DateTime(IcsClock.Clamp(Math.Min(AddBounded(before, Slack),
                    AddBounded(Math.Min(lastInstant, lastDate.Ticks), Slack))));

                // Times skipped by the clock can land on a later member of the same rule, which then counts once.
                var moved = new HashSet<long>();
                if (master.StartInstant.IsSkipped && !omitsStart) moved.Add(master.StartInstant.UtcTicks);
                foreach (DateTime local in pattern.Enumerate(firstLocal, beforeLocal, _budget)) {
                    IcsInstant instant = master.Clock.Resolve(local);
                    if (_budget.IsExhausted || local.Date > lastDate ||
                        instant.EarliestUtcTicks > lastInstant || instant.EarliestUtcTicks >= before ||
                        instant.EarliestUtcTicks > AddBounded(_collector.LatestUsefulStart, earlier)) break;
                    if (instant.UtcTicks > lastInstant) continue;
                    if (instant.IsSkipped) {
                        if (IsOmitted(master.Start, instant) || !moved.Add(instant.UtcTicks)) continue;
                    } else if (moved.Contains(instant.UtcTicks)) {
                        continue;
                    }
                    Add(WithLocal(master.Start, local), local, instant, null);
                    if (++count >= pattern.Count) break;
                }
            }

            void ReadRecurrenceDates(ContentLineProperty property) {
                string location = master.Source.Location + "/RDATE";
                if (!IcsTemporalValue.TryGetTemporalParameters(property, out string? valueType, out string? timeZoneId)) {
                    ReportInvalidValue(location);
                    return;
                }
                bool isPeriod = string.Equals(valueType, "PERIOD", StringComparison.OrdinalIgnoreCase);
                foreach (string text in property.Value.Split(',')) {
                    if (!_budget.TrySpend()) return;
                    int separator = isPeriod ? text.IndexOf('/') : -1;
                    if (isPeriod && !ValidatePeriodValue(property, text) ||
                        !IcsTemporalValue.TryParseValue(isPeriod ? text.Substring(0, separator) : text,
                            isPeriod ? null : valueType, timeZoneId, out IcsTemporalValue value)) {
                        ReportInvalidValue(location);
                        continue;
                    }
                    if (value.Kind == IcsTemporalValueKind.Date != (master.Start.Kind == IcsTemporalValueKind.Date)) {
                        Report("ICAL_RDATE_TYPE_MISMATCH",
                            "An RDATE value is a date while DTSTART has a time, or the reverse, and was not expanded.",
                            OfficeDiagnosticSeverity.Error, location, EmailDiagnosticDisposition.Skipped);
                        continue;
                    }
                    IcsClock? clock = series.Clocks.Get(value, master.Clock, location);
                    if (clock == null) continue;
                    IcsInstant instant = clock.Resolve(value.Value);
                    if (isPeriod) {
                        string end = text.Substring(separator + 1);
                        long endTicks = -1;
                        if (IcsTemporalValue.TryParseValue(end, null, timeZoneId, out IcsTemporalValue endValue))
                            endTicks = clock.Resolve(endValue.Value).UtcTicks;
                        else if (TryReadDuration(end, out Span duration))
                            endTicks = duration.GetEnd(clock, value.Value, instant.UtcTicks);
                        if (_budget.IsExhausted) return;
                        // A start the clock skipped moves forward, which can put it after the end.
                        if (endTicks < instant.UtcTicks) {
                            ReportInvalidValue(location);
                            continue;
                        }
                        periodEnds[instant.UtcTicks] = endTicks;
                        longest = Math.Max(longest, endTicks - instant.UtcTicks);
                    }
                    if (value.Kind == IcsTemporalValueKind.FloatingDateTime) value = WithLocal(master.Start, value.Value);
                    dates.Add(new RecurrenceDate(value, instant, clock));
                }
            }

            void Add(IcsTemporalValue original, DateTime local, IcsInstant instant, IcsClock? dateClock) {
                long identity = instant.UtcTicks;
                long utcTicks = identity;
                // The series date decides about date-only exceptions, whichever zone the value is written in.
                DateTime seriesDate = dateClock == null ? local.Date : master.Clock.ToLocal(utcTicks).Date;
                if (IsOmitted(original, instant) || excluded.Contains(utcTicks) || replaced.Contains(utcTicks) ||
                    excludedDates.Contains(seriesDate)) return;

                FutureChange? change = FindChange(changes, utcTicks);
                Schedule schedule = change?.Schedule ?? master;
                IcsClock clock = change == null && dateClock != null ? dateClock : schedule.Clock;
                IcsTemporalValue start = original;
                if (change != null) {
                    local = new DateTime(IcsClock.Clamp(clock.ToLocal(utcTicks).Ticks + change.LocalShift));
                    instant = clock.Resolve(local);
                    utcTicks = instant.UtcTicks;
                    start = WithLocal(schedule.Start, local);
                }
                if (IsOmitted(start, instant)) return;
                if (change != null || !periodEnds.TryGetValue(identity, out long endTicks))
                    endTicks = schedule.Span.GetEnd(clock, local, utcTicks);
                // Changes can move two occurrences to the same time, so the original start tells them apart.
                if (!Overlaps(utcTicks, endTicks) || !seen.Add(identity)) return;
                Emit(schedule, clock, original, start, utcTicks, endTicks, change != null);
            }
        }

        /// <summary>Adds changed occurrences and returns the changes that also apply to later ones, oldest first.</summary>
        private List<FutureChange> ReadOverrides(Series series, Schedule? master, HashSet<long> replaced) {
            // Two forms of one RECURRENCE-ID are revisions of the same change, so the instant identifies it.
            var latest = new Dictionary<long, (LocatedComponent Source, IcsTemporalValue Id, IcsTemporalValue Original)>();
            foreach (LocatedComponent source in series.Overrides) {
                if (!_budget.TrySpend()) break;
                string location = source.Location + "/RECURRENCE-ID";
                ContentLineProperty property = source.Component.GetFirstProperty("RECURRENCE-ID")!;
                if (!IcsTemporalValue.TryParse(property, out IcsTemporalValue id)) {
                    ReportInvalidValue(location);
                    continue;
                }
                IcsClock? clock = series.Clocks.Get(id, master?.Clock ?? _floatingClock, location);
                if (clock == null) continue;
                IcsTemporalValue original = id;
                if (master != null &&
                    id.Kind == IcsTemporalValueKind.Date != (master.Start.Kind == IcsTemporalValueKind.Date)) {
                    Report("ICAL_RECURRENCE_ID_TYPE_MISMATCH",
                        "RECURRENCE-ID is a date while DTSTART has a time, or the reverse; it was matched to the series by its date.",
                        OfficeDiagnosticSeverity.Warning, location, EmailDiagnosticDisposition.Recovered);
                    original = WithLocal(master.Start, id.Kind == IcsTemporalValueKind.Date
                        ? id.Value + master.StartLocal.TimeOfDay
                        : id.Kind == IcsTemporalValueKind.UtcDateTime
                            ? master.Clock.ToLocal(id.Value.Ticks).Date
                            : id.Value.Date);
                    clock = master.Clock;
                }
                long utcTicks = clock.Resolve(original.Value).UtcTicks;
                // A change without DTSTART starts and lasts as the series does, whichever form RECURRENCE-ID has.
                if (master != null) {
                    DateTime local = ReferenceEquals(clock, master.Clock) ? original.Value : master.Clock.ToLocal(utcTicks);
                    if (master.Clock.Resolve(local).UtcTicks == utcTicks) original = WithLocal(master.Start, local);
                }
                if (latest.TryGetValue(utcTicks, out var existing) &&
                    CompareRevision(source.Component, existing.Source.Component) < 0) continue;
                latest[utcTicks] = (source, id, original);
            }

            var changes = new List<FutureChange>();
            foreach (KeyValuePair<long, (LocatedComponent Source, IcsTemporalValue Id, IcsTemporalValue Original)> entry in latest) {
                long utcTicks = entry.Key;
                (LocatedComponent source, IcsTemporalValue id, IcsTemporalValue original) = entry.Value;
                Schedule? schedule = ReadSchedule(series, source, original, master?.Span);
                // An override that cannot be read must not hide the occurrence it belongs to.
                if (schedule == null) continue;
                replaced.Add(utcTicks);
                long startTicks = schedule.StartInstant.UtcTicks;
                long endTicks = schedule.Span.GetEnd(schedule.Clock, schedule.StartLocal, startTicks);
                if (!IsOmitted(schedule.Start, schedule.StartInstant) && Overlaps(startTicks, endTicks))
                    Emit(schedule, schedule.Clock, id, schedule.Start, startTicks, endTicks, isOverride: true);

                string? range = source.Component.GetFirstProperty("RECURRENCE-ID")!.Parameters.FirstOrDefault(parameter =>
                    string.Equals(parameter.Name, "RANGE", StringComparison.OrdinalIgnoreCase))?.Values.FirstOrDefault();
                if (range == null) continue;
                if (!string.Equals(range, "THISANDFUTURE", StringComparison.OrdinalIgnoreCase) || master == null ||
                    schedule.Start.Kind == IcsTemporalValueKind.Date != (master.Start.Kind == IcsTemporalValueKind.Date)) {
                    Report("ICAL_RECURRENCE_ID_RANGE_UNSUPPORTED",
                        "The RANGE of this change cannot be applied to the series, so it changed one occurrence only.",
                        OfficeDiagnosticSeverity.Warning, source.Location + "/RECURRENCE-ID");
                    continue;
                }
                changes.Add(new FutureChange(schedule, utcTicks,
                    schedule.StartLocal.Ticks - schedule.Clock.ToLocal(utcTicks).Ticks));
            }
            changes.Sort((left, right) => left.RecurrenceTicks.CompareTo(right.RecurrenceTicks));
            return changes;
        }

        /// <summary>Finds the latest change made to an occurrence before this one.</summary>
        private static FutureChange? FindChange(List<FutureChange> changes, long utcTicks) {
            int low = 0;
            int high = changes.Count;
            while (low < high) {
                int middle = low + (high - low) / 2;
                if (changes[middle].RecurrenceTicks < utcTicks) low = middle + 1; else high = middle;
            }
            return low == 0 ? null : changes[low - 1];
        }

        private void ReadExceptionDates(Series series, Schedule master, HashSet<long> excluded,
            HashSet<DateTime> excludedDates) {
            string location = master.Source.Location + "/EXDATE";
            foreach (ContentLineProperty property in master.Source.Component.GetProperties("EXDATE")) {
                if (!IcsTemporalValue.TryGetTemporalParameters(property, out string? valueType, out string? timeZoneId)) {
                    ReportInvalidValue(location);
                    continue;
                }
                foreach (string text in property.Value.Split(',')) {
                    if (!_budget.TrySpend()) return;
                    if (!IcsTemporalValue.TryParseValue(text, valueType, timeZoneId, out IcsTemporalValue value)) {
                        ReportInvalidValue(location);
                        continue;
                    }
                    bool isDate = value.Kind == IcsTemporalValueKind.Date;
                    if (isDate != (master.Start.Kind == IcsTemporalValueKind.Date))
                        Report("ICAL_EXDATE_TYPE_MISMATCH",
                            "EXDATE and DTSTART mix dates and date-times; occurrences on the EXDATE date were excluded.",
                            OfficeDiagnosticSeverity.Warning, location, EmailDiagnosticDisposition.Recovered);
                    if (isDate) {
                        excludedDates.Add(value.Value);
                        continue;
                    }
                    IcsClock? clock = series.Clocks.Get(value, master.Clock, location);
                    if (clock == null) continue;
                    long utcTicks = clock.Resolve(value.Value).UtcTicks;
                    if (master.Start.Kind == IcsTemporalValueKind.Date)
                        excludedDates.Add(value.Kind == IcsTemporalValueKind.UtcDateTime
                            ? master.Clock.ToLocal(utcTicks).Date
                            : value.Value.Date);
                    else excluded.Add(utcTicks);
                }
            }
        }

        /// <summary>
        /// Reads when a component starts and how long it lasts. A change without DTSTART keeps its original start, and
        /// also the length of the series when it gives no end.
        /// </summary>
        private Schedule? ReadSchedule(Series series, LocatedComponent source, IcsTemporalValue? originalStart = null,
            Span? seriesSpan = null) {
            if (!_budget.TrySpend()) return null;
            ContentLineComponent component = source.Component;
            bool isTask = string.Equals(component.Name, "VTODO", StringComparison.OrdinalIgnoreCase);
            string endName = isTask ? "DUE" : "DTEND";
            ContentLineProperty? startProperty = component.GetFirstProperty("DTSTART");
            ContentLineProperty? endProperty = component.GetFirstProperty(endName);
            IcsTemporalValue start;
            if (startProperty != null) {
                if (!IcsTemporalValue.TryParse(startProperty, out start)) {
                    ReportInvalidValue(source.Location + "/DTSTART");
                    return null;
                }
            } else if (originalStart.HasValue) {
                start = originalStart.Value;
            } else {
                bool recurs = component.GetFirstProperty("RRULE") != null || component.GetFirstProperty("RDATE") != null;
                if (recurs || !isTask || !IcsTemporalValue.TryParse(endProperty, out start)) {
                    Report("ICAL_OCCURRENCE_START_MISSING", recurs
                            ? "The series has no DTSTART, so it cannot be expanded."
                            : "The component has no date, so it has no place in a time window.",
                        recurs ? OfficeDiagnosticSeverity.Error : OfficeDiagnosticSeverity.Information,
                        source.Location, EmailDiagnosticDisposition.Skipped);
                    return null;
                }
                // A task with only a due time takes place at that time.
                startProperty = endProperty;
            }
            IcsClock? clock = series.Clocks.Get(start, _floatingClock, source.Location + "/DTSTART");
            if (clock == null) return null;
            IcsInstant instant = clock.Resolve(start.Value);

            bool isDate = start.Kind == IcsTemporalValueKind.Date;
            bool hasOnlyDue = ReferenceEquals(endProperty, startProperty) && endProperty != null;
            Span span = startProperty == null && seriesSpan.HasValue ? seriesSpan.Value
                : isDate && !hasOnlyDue ? new Span(1, 0) : default;
            IcsTemporalValue? endForm = null;
            IcsClock? endClock = null;
            if (endProperty != null && !hasOnlyDue) {
                string location = source.Location + "/" + endName;
                if (!IcsTemporalValue.TryParse(endProperty, out IcsTemporalValue end) ||
                    isDate != (end.Kind == IcsTemporalValueKind.Date)) {
                    ReportInvalidValue(location);
                } else {
                    endClock = series.Clocks.Get(end, clock, location);
                    if (endClock != null) {
                        // DTEND and DUE give every occurrence the same exact length (RFC 5545 section 3.8.5.3).
                        Span length = isDate
                            ? new Span((end.Value - start.Value).Days, 0)
                            : new Span(0, endClock.Resolve(end.Value).UtcTicks - instant.UtcTicks);
                        if (length.Days < 0 || length.ExactTicks < 0) {
                            Report("ICAL_TEMPORAL_ENDPOINT_ORDER_INVALID", endName + " is earlier than DTSTART and was ignored.",
                                OfficeDiagnosticSeverity.Warning, location, EmailDiagnosticDisposition.Recovered);
                        } else {
                            span = length;
                        }
                        if (end.Kind == IcsTemporalValueKind.ZonedDateTime || end.Kind == IcsTemporalValueKind.UtcDateTime)
                            endForm = end;
                    }
                }
            } else if (component.GetFirstProperty("DURATION") is { } durationProperty) {
                if (TryReadDuration(durationProperty.Value, out Span duration)) span = duration;
                else ReportInvalidValue(source.Location + "/DURATION");
            }
            return new Schedule(source, start, clock, instant, span, endForm ?? start,
                endForm.HasValue ? endClock! : clock);
        }

        private static bool TryReadDuration(string text, out Span span) {
            span = default;
            string value = text.Trim();
            if (!ValidateDuration(value, allowNegative: false, requireNonZero: false)) return false;
            // Weeks and days follow the calendar, hours and smaller units are exact (RFC 5545 section 3.3.6).
            int time = value.IndexOf('T');
            string days = time < 0 ? value : value.Substring(0, time);
            TimeSpan? nominal = days.EndsWith("P", StringComparison.Ordinal) ? TimeSpan.Zero : IcsDurationCodec.Parse(days);
            TimeSpan? exact = time < 0 ? TimeSpan.Zero : IcsDurationCodec.Parse("P" + value.Substring(time));
            if (!nominal.HasValue || !exact.HasValue) return false;
            span = new Span(nominal.Value.Days, exact.Value.Ticks);
            return true;
        }

        /// <summary>A date has no time that a clock could skip, so it always stays.</summary>
        private bool IsOmitted(IcsTemporalValue value, IcsInstant instant) =>
            instant.IsSkipped && _options.OmitSkippedLocalTimes && value.Kind != IcsTemporalValueKind.Date;

        private bool Overlaps(long start, long end) => end > start
            ? end > _windowStart && start < _windowEnd
            : start >= _windowStart && start < _windowEnd;

        private void Emit(Schedule schedule, IcsClock clock, IcsTemporalValue recurrenceId, IcsTemporalValue start,
            long startTicks, long endTicks, bool isOverride) {
            if (startTicks > _collector.LatestUsefulStart) {
                _collector.IsTruncated = true;
                return;
            }
            bool isDate = start.Kind == IcsTemporalValueKind.Date;
            // Values are shown on the clock people see, which has moved on when the written time was skipped.
            IcsTemporalValue shownStart = isDate ? start : WithLocal(start, clock.ToLocal(startTicks));
            IcsTemporalValue end = isDate
                ? IcsTemporalValue.Date(clock.ToLocal(endTicks))
                : ReferenceEquals(clock, schedule.Clock)
                    ? WithLocal(schedule.EndForm, schedule.EndClock.ToLocal(endTicks))
                    : WithLocal(start, clock.ToLocal(endTicks));
            var occurrence = new IcsOccurrence(schedule.Source.Component, recurrenceId, shownStart, end,
                ToDateTimeOffset(startTicks, clock), ToDateTimeOffset(endTicks, clock), isOverride);
            // Once the limit is reached the time-zone rules may be incomplete, so the offsets can't be trusted.
            if (!_budget.IsExhausted) _collector.Add(occurrence);
        }

        /// <summary>DateTimeOffset holds whole-minute offsets within 14 hours, so other offsets are rounded or shown as UTC.</summary>
        private static DateTimeOffset ToDateTimeOffset(long utcTicks, IcsClock clock) {
            long minutes = clock.GetOffset(utcTicks).Ticks / TimeSpan.TicksPerMinute;
            var utc = new DateTimeOffset(utcTicks, TimeSpan.Zero);
            long local = utcTicks + minutes * TimeSpan.TicksPerMinute;
            return Math.Abs(minutes) > 14 * 60 || local < 0 || local > DateTime.MaxValue.Ticks
                ? utc
                : utc.ToOffset(TimeSpan.FromMinutes(minutes));
        }

        /// <summary>Writes a clock value in the same form as another value.</summary>
        private static IcsTemporalValue WithLocal(IcsTemporalValue form, DateTime local) => form.Kind switch {
            IcsTemporalValueKind.Date => IcsTemporalValue.Date(DateTime.SpecifyKind(local, DateTimeKind.Unspecified)),
            IcsTemporalValueKind.UtcDateTime => IcsTemporalValue.Utc(new DateTimeOffset(local.Ticks, TimeSpan.Zero)),
            IcsTemporalValueKind.ZonedDateTime => IcsTemporalValue.Zoned(local, form.TimeZoneId!),
            _ => IcsTemporalValue.Floating(local)
        };

        private static long AddBounded(long ticks, long amount) =>
            ticks > long.MaxValue - amount ? long.MaxValue : ticks + amount;

        private void ReportInvalidValue(string location) => Report("ICAL_TEMPORAL_VALUE_INVALID",
            "A date, time or duration is invalid here and was ignored.", OfficeDiagnosticSeverity.Error, location,
            EmailDiagnosticDisposition.Skipped);

        private void Report(string code, string message, OfficeDiagnosticSeverity severity, string location,
            EmailDiagnosticDisposition disposition = EmailDiagnosticDisposition.Observed, string? limitName = null,
            long? limit = null) {
            if (!_reported.Add((code, location))) return;
            _diagnostics.Add(new EmailDiagnostic(code, message, severity, location, "ExpandOccurrences", null,
                limitName, null, limit, disposition, EmailDataLossRisk.None,
                limitName == null ? null : "Use a shorter window or raise the named limit."));
        }

        /// <summary>Finds the clock for a value, preferring the calendar's own VTIMEZONE over the system time zones.</summary>
        private sealed class ClockSource {
            private readonly OccurrenceExpander _expander;
            private readonly ContentLineComponent _calendar;
            private readonly string _location;
            private Dictionary<string, int>? _components;
            private readonly Dictionary<string, IcsClock?> _clocks =
                new Dictionary<string, IcsClock?>(StringComparer.OrdinalIgnoreCase);

            internal ClockSource(OccurrenceExpander expander, ContentLineComponent calendar, string location) {
                _expander = expander;
                _calendar = calendar;
                _location = location;
            }

            /// <summary>Returns null, after reporting it, when the value names a zone that is not known.</summary>
            internal IcsClock? Get(IcsTemporalValue value, IcsClock floatingClock, string location) {
                if (value.Kind == IcsTemporalValueKind.UtcDateTime) return UtcClock;
                if (value.Kind == IcsTemporalValueKind.Date) return _expander._floatingClock;
                if (value.Kind != IcsTemporalValueKind.ZonedDateTime) return floatingClock;
                string id = value.TimeZoneId!;
                if (!_clocks.TryGetValue(id, out IcsClock? clock)) {
                    clock = Find(id);
                    _clocks.Add(id, clock);
                }
                if (clock == null)
                    _expander.Report("ICAL_TIMEZONE_UNRESOLVED",
                        "The time zone '" + id + "' is neither defined in the calendar nor known to the system, " +
                        "so this value has no place in time.",
                        OfficeDiagnosticSeverity.Error, location, EmailDiagnosticDisposition.Skipped);
                return clock;
            }

            private static readonly IcsClock UtcClock = IcsClock.FromSystem(TimeZoneInfo.Utc);

            private IcsClock? Find(string id) {
                _components ??= ReadComponents();
                if (_components.TryGetValue(id, out int index)) {
                    string location = _location + "/VTIMEZONE[" + index.ToString(CultureInfo.InvariantCulture) + "]";
                    var issues = new List<ContentLineValidationIssue>();
                    try {
                        IcsClock clock = IcsClock.FromComponent(_calendar.Components[index], _expander._budget, issues);
                        foreach (ContentLineValidationIssue issue in issues)
                            _expander.Report(issue.Code, issue.Message, issue.Severity, location,
                                EmailDiagnosticDisposition.Recovered);
                        return clock;
                    } catch (InvalidDataException exception) {
                        _expander.Report("ICAL_TIMEZONE_INVALID",
                            exception.Message + " The system time zone of the same name is used when there is one.",
                            OfficeDiagnosticSeverity.Warning, location, EmailDiagnosticDisposition.Skipped);
                    }
                }
                return IcsSystemTimeZones.TryFind(id, out TimeZoneInfo zone) ? IcsClock.FromSystem(zone) : null;
            }

            /// <summary>Finds the first VTIMEZONE of every name in one pass.</summary>
            private Dictionary<string, int> ReadComponents() {
                var result = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int index = 0; index < _calendar.Components.Count; index++) {
                    _expander._budget.ThrowIfCancelled();
                    ContentLineComponent component = _calendar.Components[index];
                    if (!string.Equals(component.Name, "VTIMEZONE", StringComparison.OrdinalIgnoreCase)) continue;
                    string? id = component.GetFirstProperty("TZID")?.Value;
                    if (id != null && !result.ContainsKey(id)) result.Add(id, index);
                }
                return result;
            }
        }

        /// <summary>Keeps the earliest occurrences up to the limit, plus one that proves there were more.</summary>
        private sealed class OccurrenceCollector {
            private readonly int _maximum;
            private List<IcsOccurrence> _items = new List<IcsOccurrence>();

            internal OccurrenceCollector(int maximum) => _maximum = maximum;

            /// <summary>Start after which an occurrence can no longer be among the earliest ones.</summary>
            internal long LatestUsefulStart { get; private set; } = long.MaxValue;
            internal bool IsTruncated { get; set; }

            internal void Add(IcsOccurrence occurrence) {
                _items.Add(occurrence);
                if (_items.Count <= _maximum) return;
                if (LatestUsefulStart == long.MaxValue) LatestUsefulStart = _items.Max(item => item.StartInstant.UtcTicks);
                else if (_items.Count >= 2L * _maximum + 2) {
                    _items = Sort().Take(_maximum + 1).ToList();
                    LatestUsefulStart = _items[_maximum].StartInstant.UtcTicks;
                }
            }

            internal IReadOnlyList<IcsOccurrence> ToSortedList() {
                IsTruncated |= _items.Count > _maximum;
                return Sort().Take(_maximum).ToList().AsReadOnly();
            }

            private IEnumerable<IcsOccurrence> Sort() => _items.OrderBy(item => item.StartInstant.UtcTicks)
                .ThenBy(item => item.EndInstant.UtcTicks);
        }

        private sealed class LocatedComponent {
            internal LocatedComponent(ContentLineComponent component, string location) {
                Component = component;
                Location = location;
            }

            internal ContentLineComponent Component { get; }
            internal string Location { get; }
        }

        /// <summary>The components of one calendar that share a kind and a UID.</summary>
        private sealed class Series {
            internal Series(ClockSource clocks, string location) {
                Clocks = clocks;
                Location = location;
            }

            internal ClockSource Clocks { get; }
            internal string Location { get; private set; }
            internal LocatedComponent? Master { get; private set; }
            internal List<LocatedComponent> Overrides { get; } = new List<LocatedComponent>();
            internal bool IsRecurring => Master?.Component.GetFirstProperty("RRULE") != null;

            internal void SetMaster(LocatedComponent master) {
                Master = master;
                Location = master.Location;
            }
        }

        /// <summary>A length in calendar days, which follow the local clock, plus exact time.</summary>
        private readonly struct Span {
            internal Span(int days, long exactTicks) {
                Days = days;
                ExactTicks = exactTicks;
            }

            internal int Days { get; }
            internal long ExactTicks { get; }
            internal long LongestTicks => Math.Min(DateTime.MaxValue.Ticks,
                Math.Min(Days, 3652059L) * TimeSpan.TicksPerDay + Math.Min(ExactTicks, DateTime.MaxValue.Ticks));

            internal long GetEnd(IcsClock clock, DateTime startLocal, long startTicks) {
                long earliest = startTicks;
                if (Days != 0)
                    startTicks = clock.Resolve(new DateTime(IcsClock.Clamp(
                        AddBounded(startLocal.Ticks, Days * TimeSpan.TicksPerDay)))).UtcTicks;
                // A zone that skips a whole day must not end an occurrence before it starts.
                return Math.Max(earliest, IcsClock.Clamp(AddBounded(startTicks, ExactTicks)));
            }
        }

        private sealed class Schedule {
            internal Schedule(LocatedComponent source, IcsTemporalValue start, IcsClock clock, IcsInstant startInstant,
                Span span, IcsTemporalValue endForm, IcsClock endClock) {
                Source = source;
                Start = start;
                Clock = clock;
                StartInstant = startInstant;
                Span = span;
                EndForm = endForm;
                EndClock = endClock;
            }

            internal LocatedComponent Source { get; }
            internal IcsTemporalValue Start { get; }
            internal DateTime StartLocal => DateTime.SpecifyKind(Start.Value, DateTimeKind.Unspecified);
            internal IcsClock Clock { get; }
            internal IcsInstant StartInstant { get; }
            internal Span Span { get; }
            internal IcsTemporalValue EndForm { get; }
            internal IcsClock EndClock { get; }
        }

        /// <summary>A RANGE=THISANDFUTURE change, which moves every later occurrence by the same local time.</summary>
        private sealed class FutureChange {
            internal FutureChange(Schedule schedule, long recurrenceTicks, long localShift) {
                Schedule = schedule;
                RecurrenceTicks = recurrenceTicks;
                LocalShift = localShift;
            }

            internal Schedule Schedule { get; }
            internal long RecurrenceTicks { get; }
            internal long LocalShift { get; }
        }

        /// <summary>An RDATE value, which can use another time zone than the series.</summary>
        private sealed class RecurrenceDate {
            internal RecurrenceDate(IcsTemporalValue value, IcsInstant instant, IcsClock clock) {
                Value = value;
                Instant = instant;
                Clock = clock;
            }

            internal IcsTemporalValue Value { get; }
            internal IcsInstant Instant { get; }
            internal IcsClock Clock { get; }
        }
    }
}
