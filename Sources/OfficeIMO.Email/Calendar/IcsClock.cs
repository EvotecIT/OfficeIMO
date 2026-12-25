namespace OfficeIMO.Email;

/// <summary>One local clock time placed on the UTC time line, in ticks.</summary>
internal readonly struct IcsInstant {
    internal IcsInstant(long utcTicks, long earliestUtcTicks, bool isSkipped) {
        UtcTicks = utcTicks;
        EarliestUtcTicks = earliestUtcTicks;
        IsSkipped = isSkipped;
    }

    internal long UtcTicks { get; }
    /// <summary>No later local clock time resolves to an earlier instant than this one.</summary>
    internal long EarliestUtcTicks { get; }
    /// <summary>Whether the clock never shows this time, because it moved forward over it.</summary>
    internal bool IsSkipped { get; }
}

/// <summary>
/// Converts between local clock time and UTC as RFC 5545 section 3.3.5 requires: a repeated local time is its first
/// occurrence, and a skipped one uses the UTC offset before the gap.
/// </summary>
internal abstract class IcsClock {
    internal abstract IcsInstant Resolve(DateTime local);

    internal abstract TimeSpan GetOffset(long utcTicks);

    internal DateTime ToLocal(long utcTicks) =>
        new DateTime(Clamp(utcTicks + GetOffset(utcTicks).Ticks), DateTimeKind.Unspecified);

    internal static long Clamp(long ticks) => Math.Max(0, Math.Min(DateTime.MaxValue.Ticks, ticks));

    internal static IcsClock FromSystem(TimeZoneInfo zone) => new SystemClock(zone);

    /// <summary>Reads the rules of a VTIMEZONE component and adds what needed interpretation to the issues.</summary>
    /// <exception cref="InvalidDataException">The component does not define usable rules.</exception>
    internal static IcsClock FromComponent(ContentLineComponent timeZone, IcsExpansionBudget budget,
        ICollection<ContentLineValidationIssue> issues) => new ComponentClock(timeZone, budget, issues);

    private sealed class SystemClock : IcsClock {
        private readonly TimeZoneInfo _zone;

        internal SystemClock(TimeZoneInfo zone) => _zone = zone;

        internal override IcsInstant Resolve(DateTime local) {
            local = DateTime.SpecifyKind(local, DateTimeKind.Unspecified);
            long utc = Clamp(local.Ticks - IcsSystemTimeZones.GetUtcOffset(_zone, local).Ticks);
            if (!_zone.IsInvalidTime(local)) return new IcsInstant(utc, utc, isSkipped: false);
            return new IcsInstant(utc, Clamp(local.Ticks - GetOffset(utc).Ticks), isSkipped: true);
        }

        internal override TimeSpan GetOffset(long utcTicks) =>
            _zone.GetUtcOffset(new DateTime(Clamp(utcTicks), DateTimeKind.Utc));
    }

    private sealed class ComponentClock : IcsClock {
        private readonly List<Observance> _observances = new List<Observance>();
        private readonly IcsExpansionBudget _budget;
        private Transition[] _transitions = Array.Empty<Transition>();
        private long _coveredTicks = -1;

        internal ComponentClock(ContentLineComponent timeZone, IcsExpansionBudget budget,
            ICollection<ContentLineValidationIssue> issues) {
            _budget = budget;
            foreach (ContentLineComponent component in timeZone.Components) {
                if (string.Equals(component.Name, "STANDARD", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(component.Name, "DAYLIGHT", StringComparison.OrdinalIgnoreCase))
                    _observances.Add(new Observance(component, budget, issues));
            }
            if (_observances.Count == 0)
                throw new InvalidDataException("VTIMEZONE does not contain a STANDARD or DAYLIGHT observance.");
        }

        internal override IcsInstant Resolve(DateTime local) {
            Cover(local.Ticks);
            // Start at the last transition that could apply anywhere on Earth, then step back over those the clock
            // had not completed at this local time. A forward change is complete once the clock has jumped the gap.
            int index = FindLast(local.Ticks + TimeSpan.TicksPerDay);
            TimeSpan? beforeGap = null;
            TimeSpan afterGap = default;
            for (; index >= 0; index--) {
                Transition transition = _transitions[index];
                long onset = transition.UtcTicks + transition.OffsetFrom.Ticks;
                long gap = Math.Max(0, (transition.OffsetTo - transition.OffsetFrom).Ticks);
                if (local.Ticks >= onset + gap) break;
                if (!_budget.TrySpend()) break;
                if (local.Ticks < onset) continue;
                beforeGap = transition.OffsetFrom;
                afterGap = transition.OffsetTo;
            }
            if (beforeGap.HasValue)
                return new IcsInstant(Clamp(local.Ticks - beforeGap.Value.Ticks),
                    Clamp(local.Ticks - afterGap.Ticks), isSkipped: true);
            long utc = Clamp(local.Ticks - OffsetAfter(index).Ticks);
            return new IcsInstant(utc, utc, isSkipped: false);
        }

        internal override TimeSpan GetOffset(long utcTicks) {
            Cover(utcTicks);
            return OffsetAfter(FindLast(utcTicks));
        }

        private TimeSpan OffsetAfter(int index) => index >= 0
            ? _transitions[index].OffsetTo
            : _transitions.Length > 0 ? _transitions[0].OffsetFrom : TimeSpan.Zero;

        private int FindLast(long utcTicks) {
            int low = 0;
            int high = _transitions.Length;
            while (low < high) {
                int middle = low + (high - low) / 2;
                if (_transitions[middle].UtcTicks <= utcTicks) low = middle + 1; else high = middle;
            }
            return low - 1;
        }

        /// <summary>Generates the transitions up to a date. Each extension adds more than it needs, so few are made.</summary>
        private void Cover(long ticks) {
            long needed = Clamp(ticks + 2 * TimeSpan.TicksPerDay);
            if (needed <= _coveredTicks || _budget.IsExhausted) return;
            long first = _observances.Min(value => value.Start.Ticks);
            long target = Clamp(needed + Math.Max(3650 * TimeSpan.TicksPerDay, (needed - first) / 4));
            var transitions = new List<Transition>();
            // The earliest observance is always read, so its preceding offset is known before the first transition.
            var before = new DateTime(Math.Max(target, first));
            foreach (Observance observance in _observances) {
                foreach (DateTime onset in observance.GetOnsets(before, _budget))
                    transitions.Add(new Transition(Clamp(onset.Ticks - observance.OffsetFrom.Ticks),
                        observance.OffsetFrom, observance.OffsetTo));
            }
            _transitions = transitions.OrderBy(value => value.UtcTicks).ToArray();
            _coveredTicks = target;
        }

        private readonly struct Transition {
            internal Transition(long utcTicks, TimeSpan offsetFrom, TimeSpan offsetTo) {
                UtcTicks = utcTicks;
                OffsetFrom = offsetFrom;
                OffsetTo = offsetTo;
            }

            internal long UtcTicks { get; }
            internal TimeSpan OffsetFrom { get; }
            internal TimeSpan OffsetTo { get; }
        }

        private sealed class Observance {
            private readonly List<IcsRecurrenceRule> _rules = new List<IcsRecurrenceRule>();
            private readonly List<DateTime> _dates = new List<DateTime>();

            internal Observance(ContentLineComponent component, IcsExpansionBudget budget,
                ICollection<ContentLineValidationIssue> issues) {
                IcsTemporalValue? start = component.GetTemporalValue("DTSTART");
                if (!start.HasValue || start.Value.Kind != IcsTemporalValueKind.FloatingDateTime)
                    throw new InvalidDataException("A VTIMEZONE observance requires a floating DTSTART.");
                Start = start.Value.Value;
                OffsetFrom = IcsCalendarCodec.ParseUtcOffset(component.GetFirstProperty("TZOFFSETFROM")?.Value,
                    allowSeconds: true);
                OffsetTo = IcsCalendarCodec.ParseUtcOffset(component.GetFirstProperty("TZOFFSETTO")?.Value,
                    allowSeconds: true);
                foreach (ContentLineProperty property in component.GetProperties("RRULE")) {
                    if (!budget.TrySpend()) return;
                    var found = new List<ContentLineValidationIssue>();
                    IcsRecurrenceRule? rule = IcsDocument.ReadExpandableRule(component, property, found);
                    if (rule == null)
                        throw new InvalidDataException(found.First(issue =>
                            issue.Severity == OfficeDiagnosticSeverity.Error).Message);
                    foreach (ContentLineValidationIssue issue in found) issues.Add(issue);
                    _rules.Add(rule);
                }
                foreach (ContentLineProperty property in component.GetProperties("RDATE")) {
                    foreach (string text in property.Value.Split(',')) {
                        if (!budget.TrySpend()) return;
                        if (!IcsTemporalValue.TryParseValue(text, "DATE-TIME", null, out IcsTemporalValue date) ||
                            date.Kind != IcsTemporalValueKind.FloatingDateTime)
                            throw new InvalidDataException("A VTIMEZONE observance RDATE is not a floating date-time.");
                        _dates.Add(date.Value);
                    }
                }
            }

            internal DateTime Start { get; }
            internal TimeSpan OffsetFrom { get; }
            internal TimeSpan OffsetTo { get; }

            internal IEnumerable<DateTime> GetOnsets(DateTime before, IcsExpansionBudget budget) {
                if (Start > before || !budget.TrySpend()) yield break;
                yield return Start;
                foreach (DateTime date in _dates) {
                    if (!budget.TrySpend()) yield break;
                    if (date < before) yield return date;
                }
                foreach (IcsRecurrenceRule rule in _rules) {
                    var pattern = new IcsRecurrencePattern(rule, Start);
                    long? until = null;
                    if (IcsDocument.TryReadUntil(rule, out IcsTemporalValue value)) {
                        // The bound is UTC. Older producers wrote it as a local time or as a date.
                        until = value.Kind == IcsTemporalValueKind.UtcDateTime
                            ? value.Value.Ticks + OffsetFrom.Ticks
                            : value.Kind == IcsTemporalValueKind.Date
                                ? value.Value.Ticks + TimeSpan.TicksPerDay - 1
                                : value.Value.Ticks;
                    }
                    int count = 1;
                    if (pattern.Count == 1) continue;
                    foreach (DateTime onset in pattern.Enumerate(Start, before, budget)) {
                        if (onset.Ticks > until) break;
                        yield return onset;
                        if (++count >= pattern.Count) break;
                    }
                }
            }
        }
    }
}
