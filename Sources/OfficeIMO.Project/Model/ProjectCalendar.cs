namespace OfficeIMO.Project;

/// <summary>A base or derived calendar with stored working days and exceptions; no scheduling runs during editing.</summary>
public sealed partial class ProjectCalendar : ProjectNamedEntity {
    internal ProjectCalendar(ProjectDocument document, int uid) : base(document, uid) {
        WeekDays = new ProjectCollection<ProjectWeekDay>(document, () => new ProjectWeekDay(document), true, owner: this);
        Exceptions = new ProjectCollection<ProjectCalendarException>(document, () => new ProjectCalendarException(document), true, owner: this);
        WorkWeeks = new ProjectCollection<ProjectWorkWeek>(document, () => new ProjectWorkWeek(document), true, owner: this);
    }
    private ProjectCalendar? _baseCalendar;
    /// <summary>Assigns the shared base calendar reference; the referenced calendar itself is not edited.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetBaseCalendar(ProjectCalendar? calendar) { BaseCalendar = calendar; }
    /// <summary>The inherited calendar, or null for a base calendar.</summary>
    [PowerForge.Fluent.NoFluent]
    public ProjectCalendar? BaseCalendar {
        get => _baseCalendar;
        set {
            CheckReference(value);
            var visited = new HashSet<ProjectCalendar>();
            for (var current = value; current != null; current = current.BaseCalendar)
                if (current == this || !visited.Add(current)) throw new ArgumentException("Calendar inheritance must not contain a cycle.");
            SetCalendarReference(ref _baseCalendar, value, ref SourceBaseCalendarUid);
        }
    }
    private bool? _isBaseCalendar;
    /// <summary>Source base-calendar flag; null preserves absence.</summary>
    [PowerForge.Fluent.Fluent("AsBaseCalendar")]
    public bool? IsBaseCalendar { get => _isBaseCalendar; set => Set(ref _isBaseCalendar, value, true); }
    internal int? SourceBaseCalendarUid;
    internal bool HasUnqualifiedNativeRecurrence { get; set; }
    internal void BindLoadedBaseCalendar(ProjectCalendar? calendar) {
        if (!Document.Loading) throw new InvalidOperationException("Bulk calendar binding is only valid during load.");
        _baseCalendar = calendar;
    }
    /// <summary>Explicit day-of-week declarations; absent days may be inherited.</summary>
    public ProjectCollection<ProjectWeekDay> WeekDays { get; }
    /// <summary>Date exceptions, including retained unmodeled recurrence data.</summary>
    public ProjectCollection<ProjectCalendarException> Exceptions { get; }
    /// <summary>Date-bounded weekday overrides, applied after date exceptions and before the ordinary week.</summary>
    public ProjectCollection<ProjectWorkWeek> WorkWeeks { get; }

    /// <summary>Replaces the working intervals for a day without changing other calendar days.</summary>
    public ProjectWeekDay SetWorkingDay(DayOfWeek day, params ProjectWorkingTime[] times) {
        if (!Enum.IsDefined(typeof(DayOfWeek), day)) throw new ArgumentOutOfRangeException(nameof(day));
        ArgumentNullException.ThrowIfNull(times);
        EnsureAttached();
        var item = WeekDays.FirstOrDefault(d => d.Day == day) ?? WeekDays.Add();
        item.Day = day;
        item.IsWorking = times.Length != 0;
        foreach (var old in item.WorkingTimes.ToArray()) item.WorkingTimes.Remove(old);
        foreach (var time in times) {
            var range = item.WorkingTimes.Add(); range.From = time.From; range.To = time.To;
        }
        return item;
    }
}

/// <summary>A working interval in a day's local clock, without host-timezone conversion.</summary>
public readonly struct ProjectWorkingTime {
    /// <summary>Creates an interval. An end earlier than the start denotes an overnight interval; equal clocks denote a full 24 hours.</summary>
    public ProjectWorkingTime(TimeSpan from, TimeSpan to) {
        if (from < TimeSpan.Zero || from >= TimeSpan.FromDays(1)) throw new ArgumentOutOfRangeException(nameof(from));
        if (to < TimeSpan.Zero || to >= TimeSpan.FromDays(1)) throw new ArgumentOutOfRangeException(nameof(to));
        From = from; To = to;
    }
    /// <summary>Start on the local clock.</summary>
    public TimeSpan From { get; }
    /// <summary>End on the local clock.</summary>
    public TimeSpan To { get; }
    /// <summary>Creates an interval from whole hours.</summary>
    public static ProjectWorkingTime Hours(int from, int to) => new ProjectWorkingTime(TimeSpan.FromHours(from), TimeSpan.FromHours(to));
}

/// <summary>A mutable working interval retained in its enclosing day or exception.</summary>
public sealed class ProjectWorkingInterval : ProjectObject {
    internal ProjectWorkingInterval(ProjectDocument document) : base(document) { }
    private TimeSpan? _from, _to;
    /// <summary>Start on the local clock, or null for an absent source value.</summary>
    public TimeSpan? From { get => _from; set => Set(ref _from, value, true); }
    /// <summary>End on the local clock, or null for an absent source value.</summary>
    public TimeSpan? To { get => _to; set => Set(ref _to, value, true); }
}

/// <summary>An explicit weekday declaration; a missing weekday is different from a non-working one.</summary>
public sealed class ProjectWeekDay : ProjectObject {
    internal ProjectWeekDay(ProjectDocument document) : base(document) {
        WorkingTimes = new ProjectCollection<ProjectWorkingInterval>(document, () => new ProjectWorkingInterval(document), true, owner: this);
    }
    private DayOfWeek? _day;
    private bool? _isWorking;
    private DateTime? _fromDate, _toDate;
    /// <summary>Weekday, or null for a preserved special/source day definition.</summary>
    public DayOfWeek? Day { get => _day; set => Set(ref _day, value, true); }
    /// <summary>Explicit working status; null preserves absence.</summary>
    public bool? IsWorking { get => _isWorking; set => Set(ref _isWorking, value, true); }
    /// <summary>Start of a legacy date exception when Day is null; absent for ordinary weekdays.</summary>
    public DateTime? FromDate { get => _fromDate; set => Set(ref _fromDate, value, true); }
    /// <summary>End of a legacy date exception when Day is null; absent for ordinary weekdays.</summary>
    public DateTime? ToDate { get => _toDate; set => Set(ref _toDate, value, true); }
    /// <summary>Working clock intervals.</summary>
    public ProjectCollection<ProjectWorkingInterval> WorkingTimes { get; }
}

/// <summary>A date-range calendar exception. Additional recurrence metadata is preserved by XML save.</summary>
public sealed class ProjectCalendarException : ProjectObject {
    internal ProjectCalendarException(ProjectDocument document) : base(document) {
        WorkingTimes = new ProjectCollection<ProjectWorkingInterval>(document, () => new ProjectWorkingInterval(document), true, owner: this);
    }
    private string? _name;
    private DateTime? _fromDate, _toDate;
    private bool? _isWorking;
    private DateTime? _rotationStart, _rotationEnd;

    /// <summary>Week interval for a recognized weekly exception, otherwise null.</summary>
    public int? RepeatEveryWeeks { get; private set; }

    /// <summary>Selected weekdays in a recognized weekly rule, in occurrence order.</summary>
    public IReadOnlyList<DayOfWeek> RepeatOn { get; private set; } = Array.Empty<DayOfWeek>();

    internal int WeeklyMask { get; private set; }
    internal int WeeklyOccurrences { get; private set; }

    private (TimeSpan? From, TimeSpan? To)[]? _rotationTimes;

    /// <summary>Sets the weekly pattern on a bounded exception. The first and last dates must be occurrences.
    /// Use the earliest selected weekday for the start. Sunday can only be used alone.</summary>
    public ProjectCalendarException SetWeeklyPattern(int everyWeeks, params DayOfWeek[] days) {
        EnsureAttached();
        ArgumentNullException.ThrowIfNull(days);
        if (everyWeeks is < 1 or > 52) throw new ArgumentOutOfRangeException(nameof(everyWeeks));
        if (days.Length is < 1 or > 7) throw new ArgumentException("Select one to seven weekdays.", nameof(days));
        int mask = 0;
        foreach (var day in days) {
            if ((uint)day > 6 || (mask & (1 << (int)day)) != 0)
                throw new ArgumentException("Each weekday must be valid and appear once.", nameof(days));
            mask |= 1 << (int)day;
        }
        if (Document.Source?.Element(this) != null)
            throw new NotSupportedException("Changing a retained XML rule could leave conflicting legacy exception rows.");
        if (!TryReadWeeklyRule(everyWeeks, mask))
            throw new InvalidOperationException("Set matching date bounds, working status and hours before applying a supported weekly pattern.");
        Document.Touch(true);
        return this;
    }

    internal bool TryReadWeeklyRule(int period, int days, int? occurrences = null) {
        if (period is < 1 or > 52 || days is < 1 or > 127 || IsWorking != (WorkingTimes.Count > 0) ||
            FromDate is not DateTime start || ToDate is not DateTime end || end.Date < start.Date) return false;

        // Only accept weeks anchored at the first selected weekday. A Sunday crossing
        // depends on the producer's week boundary unless this is a Sunday-only rule.
        var selected = Enumerable.Range(0, 7).Where(i => (days & (1 << i)) != 0).Select(i => (DayOfWeek)i).ToArray();
        if (selected[0] != start.DayOfWeek || (selected.Length > 1 && selected[0] == DayOfWeek.Sunday)) return false;
        int span = (end.Date - start.Date).Days;
        int last = Array.IndexOf(selected, end.DayOfWeek);
        if (last < 0 || span % (7 * period) != end.DayOfWeek - start.DayOfWeek) return false;
        int count = span / (7 * period) * selected.Length + last + 1;
        if (occurrences.HasValue && occurrences != count) return false;
        RepeatEveryWeeks = period;
        RepeatOn = Array.AsReadOnly(selected);
        WeeklyMask = days;
        WeeklyOccurrences = count;
        _rotationTimes = WorkingTimes.Select(t => (t.From, t.To)).ToArray();
        _rotationStart = start;
        _rotationEnd = end;
        return true;
    }

    internal bool IsRotationEdited => RepeatEveryWeeks.HasValue &&
        (FromDate != _rotationStart || ToDate != _rotationEnd || IsWorking != (WorkingTimes.Count > 0) ||
         !_rotationTimes!.SequenceEqual(WorkingTimes.Select(t => (t.From, t.To))));

    internal bool MatchesDay(DateTime date) => !RepeatEveryWeeks.HasValue ||
        ((WeeklyMask & (1 << (int)date.DayOfWeek)) != 0 &&
         (date.Date - _rotationStart!.Value.Date).Days % (7 * RepeatEveryWeeks.Value) < 7);

    internal DateTime WeeklyOccurrence(int index) => _rotationStart!.Value.Date.AddDays(
        index / RepeatOn.Count * 7 * RepeatEveryWeeks!.Value + (RepeatOn[index % RepeatOn.Count] - RepeatOn[0]));

    /// <summary>Whether retained XML describes a recurrence rather than a qualified continuous date range.</summary>
    internal bool HasUnqualifiedRecurrence {
        get {
            var source = Document.Source?.Element(this);
            var type = source?.Element(source.Name.Namespace + "Type")?.Value;
            return type != null && (!int.TryParse(type, System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture, out var value) || value != 1);
        }
    }
    /// <summary>Exception label.</summary>
    public string? Name { get => _name; set => Set(ref _name, value); }
    /// <summary>Inclusive first date.</summary>
    public DateTime? FromDate { get => _fromDate; set => Set(ref _fromDate, value, true); }
    /// <summary>Inclusive last date.</summary>
    public DateTime? ToDate { get => _toDate; set => Set(ref _toDate, value, true); }
    /// <summary>Whether the exception supplies working intervals.</summary>
    public bool? IsWorking { get => _isWorking; set => Set(ref _isWorking, value, true); }
    /// <summary>Explicit working intervals.</summary>
    public ProjectCollection<ProjectWorkingInterval> WorkingTimes { get; }
}
