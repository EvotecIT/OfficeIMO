namespace OfficeIMO.Project;

public sealed partial class ProjectDocument {
    private void ValidateCalendars(Finding add, CancellationToken token) {
        foreach (var calendar in Calendars) {
            token.ThrowIfCancellationRequested();
            string location = "/Calendar[UID=" + calendar.Uid + "]";
            if (calendar.IsBaseCalendar == true && calendar.BaseCalendar != null)
                add("PROJECT_CALENDAR_KIND", "A base calendar cannot also inherit a resource base-calendar reference. Create a derived calendar with Calendars.Add(name, baseCalendar).", location);
            if (calendar.BaseCalendar == null && (calendar.SourceBaseCalendarUid > 0 || calendar.IsBaseCalendar == false))
                add("PROJECT_CALENDAR_REFERENCE", "A derived calendar requires an existing base calendar.", location);
            var days = new HashSet<DayOfWeek>();
            foreach (var day in calendar.WeekDays) {
                token.ThrowIfCancellationRequested();
                if (day.Day.HasValue && (!Enum.IsDefined(typeof(DayOfWeek), day.Day.Value) || !days.Add(day.Day.Value)))
                    add("PROJECT_CALENDAR_DAY", "Explicit weekdays must be valid and unique.", location);
                CheckIntervals(day.WorkingTimes, location, add, token);
                CheckWorkingStatus(day.IsWorking, day.WorkingTimes.Count, location + "/WeekDay", add);
                CheckDateRange(day.FromDate, day.ToDate, location + "/WeekDay/TimePeriod", add);
                if (day.Day == null && (!day.FromDate.HasValue || !day.ToDate.HasValue))
                    add("PROJECT_CALENDAR_PERIOD", "A legacy exception day needs a complete date range.", location);
            }
            foreach (var exception in calendar.Exceptions) {
                token.ThrowIfCancellationRequested();
                if (!exception.FromDate.HasValue || !exception.ToDate.HasValue)
                    add("PROJECT_CALENDAR_PERIOD", "An incomplete calendar-exception date range is retained in XML; calendar arithmetic and native output require both bounds.", location + "/Exception", OfficeDiagnosticSeverity.Warning);
                if (exception.IsRotationEdited)
                    add("PROJECT_CALENDAR_ROTATION_EDIT", "Editing the range or hours of a recurring exception is unsupported.", location + "/Exception");
                CheckDateRange(exception.FromDate, exception.ToDate, location + "/Exception", add);
                CheckIntervals(exception.WorkingTimes, location + "/Exception", add, token);
                CheckWorkingStatus(exception.IsWorking, exception.WorkingTimes.Count, location + "/Exception", add);
            }
            for (int weekIndex = 0; weekIndex < calendar.WorkWeeks.Count; weekIndex++) {
                var week = calendar.WorkWeeks[weekIndex];
                token.ThrowIfCancellationRequested();
                if (!week.FromDate.HasValue || !week.ToDate.HasValue)
                    add("PROJECT_CALENDAR_PERIOD", "An incomplete work-week date range is retained in XML; calendar arithmetic and native output require both bounds.", location + "/WorkWeek", OfficeDiagnosticSeverity.Warning);
                CheckDateRange(week.FromDate, week.ToDate, location + "/WorkWeek", add);
                var weekdays = new HashSet<DayOfWeek>();
                for (int dayIndex = 0; dayIndex < week.WeekDays.Count; dayIndex++) {
                    var day = week.WeekDays[dayIndex]; string dayLocation = location + "/WorkWeek[" + weekIndex + "]/WeekDay[" + dayIndex + "]";
                    if (!day.Day.HasValue || !Enum.IsDefined(typeof(DayOfWeek), day.Day.Value) || !weekdays.Add(day.Day.Value))
                        add("PROJECT_CALENDAR_DAY", "Work-week overrides require unique valid weekdays.", location + "/WorkWeek");
                    CheckIntervals(day.WorkingTimes, location + "/WorkWeek", add, token);
                    CheckWorkingStatus(day.IsWorking, day.WorkingTimes.Count, location + "/WorkWeek", add);
                    if (day.FromDate.HasValue)
                        add("PROJECT_WORK_WEEK_DAY_PERIOD", "A work-week weekday override cannot declare its own date range.", dayLocation + "/FromDate");
                    if (day.ToDate.HasValue)
                        add("PROJECT_WORK_WEEK_DAY_PERIOD", "A work-week weekday override cannot declare its own date range.", dayLocation + "/ToDate");
                }
            }
            CheckCalendarOverlaps(calendar.WorkWeeks.Select(w => (w.FromDate, w.ToDate)), location + "/WorkWeek", add, token);
            if (!calendar.HasUnqualifiedNativeRecurrence && calendar.Exceptions.Any(e => e.Pattern != null))
                CheckRecurringOverlaps(calendar, location + "/Exception", add, token);
            else if (!calendar.HasUnqualifiedNativeRecurrence)
                CheckCalendarOverlaps(calendar.Exceptions.Where(e => !e.HasUnqualifiedRecurrence && e.Pattern == null).Select(e => (e.FromDate, e.ToDate))
                    .Concat(calendar.WeekDays.Where(d => d.Day == null).Select(d => (d.FromDate, d.ToDate))), location + "/Exception", add, token);
        }
    }
    private static void CheckRecurringOverlaps(ProjectCalendar calendar, string location, Finding add, CancellationToken token) {
        // Merge occurrence streams without expanding long rotations into lists.
        // At most one entry per rule is live. Stop at the first collision.
        var queue = new SortedSet<(DateTime Start, int Id, DateTime End, int Index)>();
        for (int i = 0; i < calendar.Exceptions.Count; i++) {
            token.ThrowIfCancellationRequested();
            var rule = calendar.Exceptions[i];
            if (rule.IsRotationEdited || (rule.HasUnqualifiedRecurrence && rule.Pattern == null)) continue;
            var start = rule.FromDate?.Date ?? DateTime.MinValue;
            if (rule.Pattern != null) { var first = rule.Pattern.Occurrence(0); queue.Add((first, i, first, 0)); }
            else queue.Add((start, i, rule.ToDate?.Date ?? DateTime.MaxValue.Date, -1));
        }
        int id = calendar.Exceptions.Count;
        foreach (var day in calendar.WeekDays) {
            token.ThrowIfCancellationRequested();
            if (day.Day == null) queue.Add((day.FromDate?.Date ?? DateTime.MinValue, id++, day.ToDate?.Date ?? DateTime.MaxValue.Date, -1));
        }
        while (queue.Count > 1) {
            token.ThrowIfCancellationRequested();
            var row = queue.Min;
            queue.Remove(row);
            if (queue.Min.Start <= row.End) {
                add("PROJECT_CALENDAR_OVERLAP", "Calendar overrides at the same precedence cannot overlap inclusive dates.", location);
                return;
            }
            if (row.Index < 0) continue;
            var rule = calendar.Exceptions[row.Id];
            if (row.Index + 1 >= rule.Pattern!.Count) continue;
            var next = rule.Pattern.Occurrence(row.Index + 1);
            queue.Add((next, row.Id, next, row.Index + 1));
        }
    }

    private static void CheckCalendarOverlaps(IEnumerable<(DateTime? From, DateTime? To)> periods, string location, Finding add, CancellationToken token) {
        DateTime? previousEnd = null;
        foreach (var period in periods.OrderBy(p => p.From?.Date ?? DateTime.MinValue)) {
            token.ThrowIfCancellationRequested();
            var start = period.From?.Date ?? DateTime.MinValue;
            var finish = period.To?.Date ?? DateTime.MaxValue.Date;
            if (previousEnd.HasValue && start <= previousEnd.Value)
                add("PROJECT_CALENDAR_OVERLAP", "Calendar overrides at the same precedence cannot overlap inclusive dates.", location);
            if (!previousEnd.HasValue || finish > previousEnd.Value) previousEnd = finish;
        }
    }
    private static void CheckWorkingStatus(bool? working, int intervalCount, string location, Finding add) {
        if (working != true && intervalCount != 0)
            add("PROJECT_CALENDAR_WORKING_STATUS", "Working intervals require an explicitly working day.", location);
        else if (working == true && intervalCount == 0)
            add("PROJECT_CALENDAR_WORKING_STATUS", "An explicitly working day requires at least one working interval.", location);
    }
    private static void CheckIntervals(ProjectCollection<ProjectWorkingInterval> intervals, string location, Finding add, CancellationToken token) {
        var ranges = new List<(long Start, long Finish)>();
        long day = TimeSpan.TicksPerDay;
        foreach (var interval in intervals) {
            token.ThrowIfCancellationRequested();
            if (!interval.From.HasValue || !interval.To.HasValue || interval.From < TimeSpan.Zero || interval.From >= TimeSpan.FromDays(1) ||
                interval.To < TimeSpan.Zero || interval.To >= TimeSpan.FromDays(1)) {
                add("PROJECT_WORKING_INTERVAL", "Working intervals need clock times within a day.", location);
                continue;
            }
            long start = interval.From.Value.Ticks, finish = interval.To.Value.Ticks;
            if (finish == start) ranges.Add((0, day));
            else if (finish > start) ranges.Add((start, finish));
            else {
                ranges.Add((start, day));
                if (finish > 0) ranges.Add((0, finish));
            }
        }
        long previousFinish = -1;
        foreach (var range in ranges.OrderBy(range => range.Start).ThenBy(range => range.Finish)) {
            token.ThrowIfCancellationRequested();
            if (range.Start < previousFinish) {
                add("PROJECT_WORKING_INTERVAL_OVERLAP", "Working intervals in the same day cannot overlap; adjacent intervals may share an endpoint.", location);
                return;
            }
            previousFinish = Math.Max(previousFinish, range.Finish);
        }
    }
    private void ValidateDependencies(Finding add, CancellationToken token) {
        var outgoing = new Dictionary<ProjectTask, List<ProjectTask>>();
        var indegree = TaskIndex.Values.ToDictionary(t => t, _ => 0);
        var edges = new HashSet<string>(StringComparer.Ordinal);
        foreach (var link in Dependencies) {
            token.ThrowIfCancellationRequested();
            string location = "/Task[UID=" + link.Successor.Uid + "]/PredecessorLink";
            CheckEnum(link.Type, location + "/Type", add);
            try {
                if (link.Lag is ProjectDuration duration) {
                    decimal minutes = checked(duration.Minutes(ProjectXmlValue.MinutesPerUnit(duration.Unit, duration.IsElapsed, this)));
                    if (!ProjectXmlValue.CanRepresentMinutes(minutes)) throw new OverflowException();
                }
                decimal? rawLag = ProjectXmlCodec.DependencyLag(link, this);
                if (rawLag.HasValue && rawLag.Value != decimal.Truncate(rawLag.Value))
                    add("PROJECT_LAG_PRECISION", "MSPDI stores lag as integer tenths of a minute or integer percent; saving rounds midpoint values away from zero.", location + "/LinkLag", OfficeDiagnosticSeverity.Warning, true);
            } catch (OverflowException) {
                add("PROJECT_LAG_RANGE", "The dependency lag exceeds the representable range.", location + "/LinkLag");
            }
            if (link.CrossProject == true && link.Predecessor != null) {
                add("PROJECT_CROSS_PROJECT_REFERENCE", "A cross-project dependency cannot retain a predecessor from this project.", location);
                continue;
            }
            if (link.Predecessor == null) {
                add("PROJECT_PREDECESSOR_REFERENCE", link.CrossProject == true ? "An external predecessor is preserved but not resolved or calculated." : "The predecessor task is missing.", location,
                    link.CrossProject == true ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Error);
                continue;
            }
            if (link.Predecessor == link.Successor) add("PROJECT_DEPENDENCY_SELF", "A task cannot depend on itself.", location);
            if (!edges.Add(link.Predecessor.Uid + ":" + link.Successor.Uid)) add("PROJECT_DEPENDENCY_DUPLICATE", "A predecessor/successor relationship is duplicated.", location);
            if (!outgoing.TryGetValue(link.Predecessor, out var successors)) { successors = new List<ProjectTask>(); outgoing.Add(link.Predecessor, successors); }
            successors.Add(link.Successor); indegree[link.Successor]++;
        }
        var queue = new Queue<ProjectTask>(indegree.Where(p => p.Value == 0).Select(p => p.Key));
        int visited = 0;
        while (queue.Count != 0) {
            token.ThrowIfCancellationRequested();
            var task = queue.Dequeue(); visited++;
            if (!outgoing.TryGetValue(task, out var successors)) continue;
            foreach (var next in successors) if (--indegree[next] == 0) queue.Enqueue(next);
        }
        if (visited != indegree.Count) add("PROJECT_DEPENDENCY_CYCLE", "Task dependencies contain a cycle.", "/Project/Tasks");
    }
}
