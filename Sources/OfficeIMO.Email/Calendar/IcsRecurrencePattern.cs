namespace OfficeIMO.Email;

/// <summary>Counts expansion work, so a rule that matches nothing still ends, and observes cancellation.</summary>
internal sealed class IcsExpansionBudget {
    private readonly long _limit;
    private readonly CancellationToken _cancellationToken;

    internal IcsExpansionBudget(long limit, CancellationToken cancellationToken) {
        _limit = limit;
        _cancellationToken = cancellationToken;
    }

    internal long Used { get; private set; }
    internal bool IsExhausted { get; private set; }

    internal void ThrowIfCancelled() => _cancellationToken.ThrowIfCancellationRequested();

    internal bool TrySpend(int amount = 1) {
        ThrowIfCancelled();
        if (IsExhausted) return false;
        if (amount > _limit - Used) {
            IsExhausted = true;
            return false;
        }
        Used += amount;
        return true;
    }
}

/// <summary>
/// Generates the local clock values of one validated RFC 5545 recurrence rule in ascending order. DTSTART itself is
/// not generated, because it belongs to the recurrence set whether or not the rule matches it.
/// </summary>
internal sealed class IcsRecurrencePattern {
    private enum Unit { Second, Minute, Hour, Day, Week, Month, Year }

    private static readonly string[] WeekdayNames = { "SU", "MO", "TU", "WE", "TH", "FR", "SA" };

    private readonly DateTime _start;
    private readonly Unit _unit;
    private readonly long _interval;
    private readonly DayOfWeek _weekStart;
    private readonly HashSet<int>? _months;
    private readonly HashSet<int>? _weekNumbers;
    private readonly HashSet<int>? _yearDays;
    private readonly HashSet<int>? _monthDays;
    private readonly List<KeyValuePair<int, DayOfWeek>>? _weekdays;
    private readonly int[]? _hours;
    private readonly int[]? _minutes;
    private readonly int[]? _seconds;
    private readonly int[]? _positions;
    private readonly int _firstYear;

    /// <summary>Compiles a rule that already passed validation.</summary>
    internal IcsRecurrencePattern(IcsRecurrenceRule rule, DateTime start) {
        _start = start;
        _unit = ParseUnit(rule.Frequency!);
        _interval = rule.Interval ?? 1;
        Count = rule.Count;
        string? weekStart = rule.GetValue("WKST");
        _weekStart = weekStart == null ? DayOfWeek.Monday : ParseWeekday(weekStart);
        _months = ParseSet(rule, "BYMONTH");
        _weekNumbers = ParseSet(rule, "BYWEEKNO");
        _yearDays = ParseSet(rule, "BYYEARDAY");
        _monthDays = ParseSet(rule, "BYMONTHDAY");
        _weekdays = rule.GetValue("BYDAY")?.Split(',').Select(item => new KeyValuePair<int, DayOfWeek>(
            item.Length == 2 ? 0 : ParseInteger(item.Substring(0, item.Length - 2)),
            ParseWeekday(item.Substring(item.Length - 2)))).Distinct().ToList();
        _hours = ParseList(rule, "BYHOUR");
        _minutes = ParseList(rule, "BYMINUTE");
        // A clock without leap seconds reads second 60 as second 59 (RFC 5545 section 3.3.5).
        _seconds = ParseList(rule, "BYSECOND")?.Select(value => Math.Min(value, 59)).Distinct().ToArray();
        _positions = ParseList(rule, "BYSETPOS");
        // INTERVAL counts from the year DTSTART is an occurrence of, which its week number can move by one.
        _firstYear = _weekNumbers != null && MatchesWeekNumber(start) ? WeekYear(start.Ticks) : start.Year;

        // Whatever the rule leaves open comes from DTSTART.
        if (_monthDays == null && _yearDays == null && _weekdays == null) {
            if (_unit == Unit.Week || _weekNumbers != null) {
                _weekdays = new List<KeyValuePair<int, DayOfWeek>> {
                    new KeyValuePair<int, DayOfWeek>(0, start.DayOfWeek)
                };
            } else if (_unit == Unit.Month || _unit == Unit.Year) {
                _monthDays = new HashSet<int> { start.Day };
                if (_unit == Unit.Year) _months ??= new HashSet<int> { start.Month };
            }
        }
        if (_unit >= Unit.Day) _hours ??= new[] { start.Hour };
        if (_unit >= Unit.Hour) _minutes ??= new[] { start.Minute };
        if (_unit >= Unit.Minute) _seconds ??= new[] { start.Second };
    }

    /// <summary>COUNT, which includes DTSTART.</summary>
    internal int? Count { get; }

    /// <summary>
    /// Enumerates matches later than DTSTART and earlier than <paramref name="before"/>. A rule without COUNT starts
    /// near <paramref name="from"/> instead of walking the whole series, so earlier matches may be left out.
    /// </summary>
    internal IEnumerable<DateTime> Enumerate(DateTime from, DateTime before, IcsExpansionBudget budget) {
        DateTime lowest = !Count.HasValue && from > _start ? from : _start;
        long index = FirstPeriod(lowest);
        while (TryGetPeriodStart(index, out long periodTicks) && periodTicks < before.Ticks) {
            if (!budget.TrySpend()) yield break;
            DateTime[] days;
            int[] hours = _hours ?? Array.Empty<int>();
            int[] minutes = _minutes ?? Array.Empty<int>();
            int[] seconds = _seconds ?? Array.Empty<int>();
            if (_unit < Unit.Day) {
                var period = new DateTime(periodTicks);
                if (TryGetNextPossiblePeriod(period, out DateTime next)) {
                    if (next == DateTime.MaxValue) yield break;
                    index = Math.Max(index + 1, PeriodAtOrAfter(next));
                    continue;
                }
                days = new[] { period };
                hours = SingleZero;
                if (_unit <= Unit.Minute) minutes = SingleZero;
                if (_unit == Unit.Second) seconds = SingleZero;
            } else {
                days = SelectDays(periodTicks, budget);
                if (budget.IsExhausted) yield break;
            }
            index++;

            // The candidates are addressed by position, so a dense set never has to be held in memory.
            long timesPerDay = (long)hours.Length * minutes.Length * seconds.Length;
            long total = days.Length * timesPerDay;
            if (_positions != null) {
                if (!budget.TrySpend(_positions.Length)) yield break;
                foreach (long position in _positions.Select(value => value > 0 ? value - 1L : total + value)
                             .Where(value => value >= 0 && value < total).Distinct().OrderBy(value => value)) {
                    DateTime candidate = At(position);
                    if (candidate <= _start || candidate < lowest) continue;
                    if (candidate >= before || !budget.TrySpend()) yield break;
                    yield return candidate;
                }
                continue;
            }
            long low = 0;
            long high = total;
            while (low < high) {
                long middle = low + (high - low) / 2;
                if (At(middle) < lowest) low = middle + 1; else high = middle;
            }
            for (long position = low; position < total; position++) {
                DateTime candidate = At(position);
                if (candidate <= _start) continue;
                if (candidate >= before || !budget.TrySpend()) yield break;
                yield return candidate;
            }

            DateTime At(long position) {
                long time = position % timesPerDay;
                int second = seconds[(int)(time % seconds.Length)];
                time /= seconds.Length;
                int minute = minutes[(int)(time % minutes.Length)];
                int hour = hours[(int)(time / minutes.Length)];
                return days[(int)(position / timesPerDay)].AddTicks(
                    (hour * 3600L + minute * 60L + second) * TimeSpan.TicksPerSecond);
            }
        }
    }

    private static readonly int[] SingleZero = { 0 };

    private long UnitTicks => _unit switch {
        Unit.Second => TimeSpan.TicksPerSecond,
        Unit.Minute => TimeSpan.TicksPerMinute,
        Unit.Hour => TimeSpan.TicksPerHour,
        Unit.Day => TimeSpan.TicksPerDay,
        _ => 7 * TimeSpan.TicksPerDay
    };

    /// <summary>Start of the period that contains DTSTART. A first week can begin before the first supported date.</summary>
    private long BaseTicks => _unit == Unit.Week
        ? _start.Date.Ticks - ((int)_start.DayOfWeek - (int)_weekStart + 7) % 7 * TimeSpan.TicksPerDay
        : _start.Ticks - _start.Ticks % UnitTicks;

    /// <summary>Fixed-length step. A step longer than the calendar leaves only the first period.</summary>
    private long StepTicks => _interval > DateTime.MaxValue.Ticks / UnitTicks
        ? long.MaxValue
        : _interval * UnitTicks;

    private long FirstPeriod(DateTime lowest) {
        if (lowest <= _start) return 0;
        if (_unit == Unit.Year) return Math.Max(0, YearOf(lowest) - _firstYear) / _interval;
        if (_unit == Unit.Month) return (MonthIndex(lowest) - MonthIndex(_start)) / _interval;
        return (lowest.Ticks - BaseTicks) / StepTicks;
    }

    private long PeriodAtOrAfter(DateTime value) {
        long distance = value.Ticks - BaseTicks;
        return distance / StepTicks + (distance % StepTicks == 0 ? 0 : 1);
    }

    private bool TryGetPeriodStart(long index, out long ticks) {
        ticks = 0;
        if (_weekNumbers != null) {
            long year = _firstYear + index * _interval;
            if (year > 9999) return false;
            ticks = StartOfWeek(new DateTime((int)year, 1, 4).Ticks);
            return true;
        }
        if (_unit == Unit.Year || _unit == Unit.Month) {
            // Both operands stay far below the overflow point: the index ends at year 9999.
            long month = _unit == Unit.Year
                ? (_start.Year - 1 + index * _interval) * 12
                : MonthIndex(_start) + index * _interval;
            if (month >= 9999 * 12) return false;
            ticks = new DateTime((int)(month / 12) + 1, (int)(month % 12) + 1, 1).Ticks;
            return true;
        }
        long start = BaseTicks;
        if (index != 0 && index > (DateTime.MaxValue.Ticks - start) / StepTicks) return false;
        ticks = start + index * StepTicks;
        return ticks <= DateTime.MaxValue.Ticks;
    }

    /// <summary>The year a date counts in. Numbered weeks, which only yearly rules have, can cross into the next year.</summary>
    private int YearOf(DateTime value) => _weekNumbers == null ? value.Year : WeekYear(value.Ticks);

    /// <summary>A week belongs to the year of its fourth day, so its first days can be in the December before.</summary>
    private int WeekYear(long ticks) {
        long fourth = StartOfWeek(ticks) + 3 * TimeSpan.TicksPerDay;
        return fourth < 0 ? 1 : fourth > DateTime.MaxValue.Ticks ? 10000 : new DateTime(fourth).Year;
    }

    /// <summary>First day of a week. Day zero of the calendar is a Monday.</summary>
    private long StartOfWeek(long ticks) {
        long day = ticks / TimeSpan.TicksPerDay;
        return (day - (day + 8 - (int)_weekStart) % 7) * TimeSpan.TicksPerDay;
    }

    private static long MonthIndex(DateTime value) => (value.Year - 1) * 12L + value.Month - 1;

    /// <summary>
    /// For HOURLY and shorter rules, reports whether a period fails a limiting part and where the next period that
    /// could pass begins. Skipping whole months, days, hours and minutes keeps sparse rules cheap.
    /// </summary>
    private bool TryGetNextPossiblePeriod(DateTime period, out DateTime next) {
        if (_months != null && !_months.Contains(period.Month)) {
            var month = new DateTime(period.Year, period.Month, 1);
            next = month.Year == 9999 && month.Month == 12 ? DateTime.MaxValue : month.AddMonths(1);
            return true;
        }
        long unit = 0;
        if (!MatchesDay(period.Date)) unit = TimeSpan.TicksPerDay;
        else if (_hours != null && Array.IndexOf(_hours, period.Hour) < 0) unit = TimeSpan.TicksPerHour;
        else if (_unit <= Unit.Minute && _minutes != null && Array.IndexOf(_minutes, period.Minute) < 0)
            unit = TimeSpan.TicksPerMinute;
        else if (_unit == Unit.Second && _seconds != null && Array.IndexOf(_seconds, period.Second) < 0)
            unit = TimeSpan.TicksPerSecond;
        next = period;
        if (unit == 0) return false;
        long following = period.Ticks - period.Ticks % unit;
        next = following > DateTime.MaxValue.Ticks - unit ? DateTime.MaxValue : new DateTime(following + unit);
        return true;
    }

    private DateTime[] SelectDays(long periodTicks, IcsExpansionBudget budget) {
        var days = new List<DateTime>();
        if (_weekNumbers != null) {
            const long week = 7 * TimeSpan.TicksPerDay;
            bool isLong = WeekYear(periodTicks + 52 * week) == WeekYear(periodTicks + week);
            AddDays(periodTicks, isLong ? 53 * 7 : 52 * 7);
        } else if (_unit == Unit.Year) {
            int year = new DateTime(periodTicks).Year;
            for (int month = 1; month <= 12; month++) {
                if (_months != null && !_months.Contains(month)) continue;
                AddDays(new DateTime(year, month, 1).Ticks, DateTime.DaysInMonth(year, month));
            }
        } else if (_unit == Unit.Month) {
            var month = new DateTime(periodTicks);
            if (_months == null || _months.Contains(month.Month))
                AddDays(periodTicks, DateTime.DaysInMonth(month.Year, month.Month));
        } else {
            AddDays(periodTicks, _unit == Unit.Week ? 7 : 1);
        }
        return days.ToArray();

        void AddDays(long first, int count) {
            if (!budget.TrySpend(count)) return;
            for (int offset = 0; offset < count; offset++) {
                long ticks = first + offset * TimeSpan.TicksPerDay;
                if (ticks < 0 || ticks > DateTime.MaxValue.Ticks) continue;
                var day = new DateTime(ticks);
                if (MatchesDay(day)) days.Add(day);
            }
        }
    }

    private bool MatchesDay(DateTime day) {
        if (_months != null && !_months.Contains(day.Month)) return false;
        if (_weekNumbers != null && !MatchesWeekNumber(day)) return false;
        int daysInYear = DateTime.IsLeapYear(day.Year) ? 366 : 365;
        if (_yearDays != null && !ContainsOrdinal(_yearDays, day.DayOfYear, daysInYear)) return false;
        int daysInMonth = DateTime.DaysInMonth(day.Year, day.Month);
        if (_monthDays != null && !ContainsOrdinal(_monthDays, day.Day, daysInMonth)) return false;
        if (_weekdays == null) return true;
        // A numbered weekday counts within the month, or within the year when a yearly rule names no month.
        bool withinYear = _unit == Unit.Year && _months == null;
        int position = withinYear ? day.DayOfYear : day.Day;
        int length = withinYear ? daysInYear : daysInMonth;
        foreach (KeyValuePair<int, DayOfWeek> weekday in _weekdays) {
            if (weekday.Value != day.DayOfWeek) continue;
            if (weekday.Key == 0 || weekday.Key == (position - 1) / 7 + 1 ||
                weekday.Key == -((length - position) / 7 + 1)) return true;
        }
        return false;
    }

    /// <summary>ISO 8601 week numbering, with the week starting on WKST: a week belongs to the year of its fourth day.</summary>
    private bool MatchesWeekNumber(DateTime day) {
        int offset = ((int)day.DayOfWeek - (int)_weekStart + 7) % 7;
        long fourthTicks = day.Ticks + (3 - offset) * TimeSpan.TicksPerDay;
        if (fourthTicks < 0) return false;
        if (fourthTicks > DateTime.MaxValue.Ticks) return _weekNumbers!.Contains(1);
        var fourth = new DateTime(fourthTicks);
        var lastDay = new DateTime(fourth.Year, 12, 31);
        int lastFourth = lastDay.DayOfYear - ((int)lastDay.DayOfWeek - (int)fourth.DayOfWeek + 7) % 7;
        return ContainsOrdinal(_weekNumbers!, (fourth.DayOfYear - 1) / 7 + 1, (lastFourth - 1) / 7 + 1);
    }

    private static bool ContainsOrdinal(HashSet<int> values, int position, int length) =>
        values.Contains(position) || values.Contains(position - length - 1);

    private static HashSet<int>? ParseSet(IcsRecurrenceRule rule, string name) {
        int[]? values = ParseList(rule, name);
        return values == null ? null : new HashSet<int>(values);
    }

    private static int[]? ParseList(IcsRecurrenceRule rule, string name) =>
        rule.GetValue(name)?.Split(',').Select(ParseInteger).Distinct().OrderBy(value => value).ToArray();

    private static int ParseInteger(string value) =>
        int.Parse(value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);

    private static DayOfWeek ParseWeekday(string value) =>
        (DayOfWeek)Array.IndexOf(WeekdayNames, value.ToUpperInvariant());

    private static Unit ParseUnit(string frequency) => frequency.ToUpperInvariant() switch {
        "SECONDLY" => Unit.Second,
        "MINUTELY" => Unit.Minute,
        "HOURLY" => Unit.Hour,
        "DAILY" => Unit.Day,
        "WEEKLY" => Unit.Week,
        "MONTHLY" => Unit.Month,
        "YEARLY" => Unit.Year,
        _ => throw new FormatException("The recurrence frequency is not registered.")
    };
}
