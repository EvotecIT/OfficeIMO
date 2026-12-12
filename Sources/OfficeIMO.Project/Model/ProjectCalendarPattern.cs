namespace OfficeIMO.Project;

public sealed partial class ProjectCalendarException {
    internal ProjectCalendarPattern? Pattern { get; private set; }
    internal bool PatternReplaced { get; private set; }
    internal int RetainedMirrorCount { get; private set; } = int.MaxValue;
    internal int NativeExceptionId { get; set; }
    private (TimeSpan? From, TimeSpan? To)[]? _patternTimes;

    /// <summary>Returns a detached copy of the supported recurrence, or null for a range or unknown pattern.</summary>
    public ProjectRecurrenceRule? GetRecurrence() => Pattern?.ToRule();

    /// <summary>Sets the exception bounds from a finite weekly, monthly or yearly pattern.
    /// Set working status and hours first. Start must be local midnight.</summary>
    public ProjectCalendarException SetRecurrence(ProjectRecurrenceRule rule) {
        EnsureAttached();
        ArgumentNullException.ThrowIfNull(rule);
        if (IsWorking != (WorkingTimes.Count > 0))
            throw new InvalidOperationException("Set matching working status and hours before applying a recurrence.");
        var pattern = ProjectCalendarPattern.Create(rule) ??
            throw new ArgumentException("Unsupported or incomplete calendar exception recurrence.", nameof(rule));
        int retain = 0;
        if (Document.Source is { } source && !source.CanReplaceRecurrence(this, pattern, out retain))
            throw new NotSupportedException("Changing this XML rule could remove or misalign retained legacy exception rows.");
        using (Document.BeginUpdate()) {
            RetainedMirrorCount = retain;
            FromDate = pattern.Start;
            ToDate = pattern.End;
            PatternReplaced = true;
            Remember(pattern);
            Document.Touch(true);
        }
        return this;
    }

    internal bool AcceptPattern(ProjectCalendarPattern? pattern) {
        if (pattern == null || IsWorking != (WorkingTimes.Count > 0) || FromDate != pattern.Start || ToDate != pattern.End)
            return false;
        Remember(pattern);
        return true;
    }

    private void Remember(ProjectCalendarPattern pattern) {
        Pattern = pattern;
        _patternTimes = WorkingTimes.Select(t => (t.From, t.To)).ToArray();
    }

    internal bool IsRotationEdited => Pattern != null &&
        (FromDate != Pattern.Start || ToDate != Pattern.End || IsWorking != (WorkingTimes.Count > 0) ||
         !_patternTimes!.SequenceEqual(WorkingTimes.Select(t => (t.From, t.To))));

    internal bool MatchesDay(DateTime date) => Pattern?.Matches(date) ?? true;
}

// The same finite rule feeds XML mirrors, native records, overlap validation and calendar arithmetic.
// Index directly into the requested occurrence, even for long date ranges.
internal sealed class ProjectCalendarPattern {
    internal readonly DateTime Start, End;
    internal readonly int Type, Period, Mask, Month, Day, Position, Item, Count;
    private readonly DayOfWeek[] _days;
    private readonly DateTime _anchor;
    private readonly int _firstIndex;

    private ProjectCalendarPattern(DateTime start, int count, int type, int period, int mask, int month, int day, int position, int item) {
        Start = start;
        Count = count;
        Type = type;
        Period = period;
        Mask = mask;
        Month = month;
        Day = day;
        Position = position;
        Item = item;
        _days = Enumerable.Range(0, 7).Where(i => (mask & (1 << i)) != 0).Select(i => (DayOfWeek)i).ToArray();
        if (type == 6) _firstIndex = Array.IndexOf(_days, start.DayOfWeek);
        _anchor = new DateTime(start.Year, type is 2 or 3 ? month + 1 : start.Month, 1);
        if (type != 6 && InMonth(_anchor) < start) _anchor = _anchor.AddMonths(Period);
        End = Occurrence(count - 1).AddMinutes(1439);
    }

    internal static ProjectCalendarPattern? Create(ProjectRecurrenceRule rule) {
        if (rule.DaysOfWeek.Count > 7 || rule.FirstDayOfWeek is not (DayOfWeek.Monday or DayOfWeek.Sunday) ||
            rule.Count is < 1 or > 100000 || rule.Interval is < 1 or > 52) return null;
        if (rule.Frequency == ProjectRecurrenceFrequency.Weekly) {
            if (rule.UseLastDayOfShortMonths || rule.Month != null || rule.DayOfMonth != null || rule.WeekDay != null || rule.WeekOrdinal != null) return null;
            int mask = 0;
            foreach (var day in rule.DaysOfWeek) {
                if ((uint)day > 6 || (mask & (1 << (int)day)) != 0) return null;
                mask |= 1 << (int)day;
            }
            // Mixed Sunday selections change meaning across multi-week period boundaries.
            if (rule.Interval > 1 && (mask & 1) != 0 && mask != 1 && rule.FirstDayOfWeek != DayOfWeek.Sunday) return null;
            return Decode(rule.Start, rule.Count, 6, rule.Interval, mask == 0 ? 1 << (int)rule.Start.DayOfWeek : mask);
        }
        bool yearly = rule.Frequency == ProjectRecurrenceFrequency.Yearly;
        if ((!yearly && rule.Frequency != ProjectRecurrenceFrequency.Monthly) || rule.DaysOfWeek.Count != 0 ||
            (yearly ? rule.Interval != 1 : rule.Month.HasValue) || rule.Month is < 1 or > 12 ||
            rule.WeekDay.HasValue != rule.WeekOrdinal.HasValue || rule.WeekDay.HasValue && rule.DayOfMonth.HasValue ||
            rule.WeekOrdinal.HasValue && rule.WeekOrdinal != -1 && rule.WeekOrdinal is < 1 or > 4 ||
            rule.WeekDay.HasValue && (uint)rule.WeekDay.Value > 6) return null;
        if (rule.WeekDay.HasValue && rule.UseLastDayOfShortMonths) return null;
        if (!rule.WeekDay.HasValue && !rule.UseLastDayOfShortMonths &&
            (rule.DayOfMonth ?? rule.Start.Day) > (yearly ? DateTime.DaysInMonth(2001, rule.Month ?? rule.Start.Month) : 28)) return null;
        int type = (yearly ? 2 : 4) + (rule.WeekDay.HasValue ? 1 : 0);
        return Decode(rule.Start, rule.Count, type, yearly ? 12 : rule.Interval, 0,
            yearly ? (rule.Month ?? rule.Start.Month) - 1 : 0, rule.WeekDay.HasValue ? 0 : rule.DayOfMonth ?? rule.Start.Day,
            rule.WeekOrdinal == -1 ? 4 : (rule.WeekOrdinal ?? 1) - 1, rule.WeekDay.HasValue ? (int)rule.WeekDay.Value + 3 : 0);
    }

    internal static ProjectCalendarPattern? Decode(DateTime start, int count, int type, int period, int mask = 0,
        int month = 0, int day = 0, int position = 0, int item = 0) {
        if (start.TimeOfDay != TimeSpan.Zero || start.Kind != DateTimeKind.Unspecified ||
            type is < 2 or > 6 || count is < 1 or > 100000 || period is < 1 or > 52) return null;
        if (type == 6) {
            int first = 1 << (int)start.DayOfWeek;
            if (mask is < 1 or > 127 || (mask & first) == 0) return null;
        } else {
            if (month is < 0 or > 11 || (type is 2 or 3 && period != 12)) return null;
            if (type is 2 or 4) {
                if (day is < 1 or > 31 || type == 2 && day > DateTime.DaysInMonth(2000, month + 1)) return null;
            } else if (position is < 0 or > 4 || item is < 3 or > 9) return null;
        }
        try {
            return new ProjectCalendarPattern(start, count, type, period, mask, month, day, position, item);
        } catch (ArgumentOutOfRangeException) {
            return null;
        }
    }

    internal ProjectRecurrenceRule ToRule() {
        var rule = new ProjectRecurrenceRule {
            Start = Start, Count = Count, Interval = Type is 2 or 3 ? 1 : Period,
            Frequency = Type == 6 ? ProjectRecurrenceFrequency.Weekly :
                Type < 4 ? ProjectRecurrenceFrequency.Yearly : ProjectRecurrenceFrequency.Monthly
        };
        if (Type is 2 or 3) rule.Month = Month + 1;
        if (Type is 2 or 4) {
            rule.DayOfMonth = Day;
            rule.UseLastDayOfShortMonths = Day > (Type == 2 ? DateTime.DaysInMonth(2001, Month + 1) : 28);
        }
        if (Type is 3 or 5) {
            rule.WeekDay = (DayOfWeek)(Item - 3);
            rule.WeekOrdinal = Position == 4 ? -1 : Position + 1;
        }
        if (Type == 6 && (Mask & 1) != 0) rule.FirstDayOfWeek = DayOfWeek.Sunday;
        foreach (var day in _days) rule.DaysOfWeek.Add(day);
        return rule;
    }

    internal DateTime Occurrence(int index) => Type == 6
        ? Start.AddDays((index + _firstIndex) / _days.Length * 7 * Period +
            (_days[(index + _firstIndex) % _days.Length] - Start.DayOfWeek))
        : InMonth(_anchor.AddMonths(index * Period));

    private DateTime InMonth(DateTime first) {
        if (Type is 2 or 4) return first.AddDays(Math.Min(Day, DateTime.DaysInMonth(first.Year, first.Month)) - 1);
        int delta = (Item - 3 - (int)first.DayOfWeek + 7) % 7;
        int last = DateTime.DaysInMonth(first.Year, first.Month) - 1;
        return first.AddDays(delta + 7 * (Position == 4 ? (last - delta) / 7 : Position));
    }

    internal bool Matches(DateTime date) {
        if (Type == 6) return (Mask & (1 << (int)date.DayOfWeek)) != 0 && ((date.Date - Start).Days + (int)Start.DayOfWeek) / 7 % Period == 0;
        int months = (date.Year - _anchor.Year) * 12 + date.Month - _anchor.Month;
        return months >= 0 && months % Period == 0 && InMonth(new DateTime(date.Year, date.Month, 1)) == date.Date;
    }
}
