using System.Xml.Linq;

namespace OfficeIMO.Project;

internal static partial class ProjectXmlCodec {
    private static readonly string[] DayOrder = "DayType DayWorking TimePeriod WorkingTimes".Split(' ');
    private static readonly string[] ExceptionOrder = "EnteredByOccurrences TimePeriod Occurrences Name Type Period DaysOfWeek MonthItem MonthPosition Month MonthDay DayWorking WorkingTimes".Split(' ');
    private static void ReadCalendar(ProjectCalendar calendar, XElement element, ProjectLoadOptions options,
        ref int entities, CancellationToken token) {
        var ns = element.Name.Namespace;
        calendar.Name = (string?)element.Element(ns + "Name");
        calendar.Guid = element.Element(ns + "GUID") is XElement guid ? ProjectXmlValue.ParseGuid(guid.Value) : (Guid?)null;
        calendar.IsBaseCalendar = (bool?)element.Element(ns + "IsBaseCalendar");
        calendar.SourceBaseCalendarUid = (int?)element.Element(ns + "BaseCalendarUID");
        foreach (var day in Children(element, "WeekDays", "WeekDay")) {
            token.ThrowIfCancellationRequested(); CheckEntities(++entities, options);
            var item = calendar.WeekDays.Add(); Attach(calendar.Document, item, day);
            item.Day = ParseDayType(day.Element(ns + "DayType"), true);
            item.IsWorking = (bool?)day.Element(ns + "DayWorking");
            var legacyPeriod = day.Element(ns + "TimePeriod");
            item.FromDate = legacyPeriod?.Element(ns + "FromDate") is XElement legacyFrom ? ProjectXmlValue.ParseDate(legacyFrom.Value) : (DateTime?)null;
            item.ToDate = legacyPeriod?.Element(ns + "ToDate") is XElement legacyTo ? ProjectXmlValue.ParseDate(legacyTo.Value) : (DateTime?)null;
            ReadWorkingTimes(item.WorkingTimes, day, calendar.Document, options, ref entities, token);
        }
        var legacyByPattern = new Dictionary<string, Queue<ProjectWeekDay>>(StringComparer.Ordinal);
        var legacyEnds = new Dictionary<DateTime, DateTime?>();
        foreach (var day in calendar.WeekDays.Where(day => day.Day == null)) {
            if (day.FromDate is DateTime first)
                legacyEnds[first] = legacyEnds.ContainsKey(first) ? null : day.ToDate;
            token.ThrowIfCancellationRequested();
            string key = CalendarPattern(day.FromDate, day.ToDate, day.IsWorking, day.WorkingTimes, token);
            if (!legacyByPattern.TryGetValue(key, out var queue)) { queue = new Queue<ProjectWeekDay>(); legacyByPattern.Add(key, queue); }
            queue.Enqueue(day);
        }
        var mirrored = new HashSet<ProjectWeekDay>();
        foreach (var exception in Children(element, "Exceptions", "Exception")) {
            token.ThrowIfCancellationRequested(); CheckEntities(++entities, options);
            var item = calendar.Exceptions.Add(); Attach(calendar.Document, item, exception);
            item.Name = (string?)exception.Element(ns + "Name");
            item.IsWorking = (bool?)exception.Element(ns + "DayWorking");
            var period = exception.Element(ns + "TimePeriod");
            item.FromDate = period?.Element(ns + "FromDate") is XElement from ? ProjectXmlValue.ParseDate(from.Value) : (DateTime?)null;
            item.ToDate = period?.Element(ns + "ToDate") is XElement to ? ProjectXmlValue.ParseDate(to.Value) : (DateTime?)null;
            ReadWorkingTimes(item.WorkingTimes, exception, calendar.Document, options, ref entities, token);
            int Field(string name) => int.TryParse((string?)exception.Element(ns + name),
                System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out var value) ? value : -1;
            int type = Field("Type");
            if (type is >= 2 and <= 6 && item.FromDate is DateTime start)
                item.AcceptPattern(ProjectCalendarPattern.Decode(start, Field("Occurrences"), type,
                    type is 2 or 3 ? 12 : Field("Period"), type == 6 ? Field("DaysOfWeek") : 0,
                    type is 2 or 3 ? Field("Month") : 0, type is 2 or 4 ? Field("MonthDay") : 0,
                    type is 3 or 5 ? Field("MonthPosition") : 0, type is 3 or 5 ? Field("MonthItem") : 0));
            if (item.Pattern != null) {
                // Consume only producer-supplied mirrors. The first missing row ends the scan
                // so a distant end date cannot expand into thousands of generated records.
                var source = calendar.Document.Source!;
                var rows = new List<(XElement Row, int Covered)>();
                int covered = 0;
                while (covered < item.Pattern.Count) {
                    var date = item.Pattern.Occurrence(covered);
                    token.ThrowIfCancellationRequested();
                    // Project groups adjacent days into one range. Check the last occurrence
                    // directly so one legacy row never requires expanding the whole series.
                    if (!legacyEnds.TryGetValue(date, out var end) || !end.HasValue ||
                        end.Value.TimeOfDay != TimeSpan.FromMinutes(1439)) break;
                    int last = covered + (end.Value.Date - date).Days;
                    if (last < covered || last >= item.Pattern.Count || item.Pattern.Occurrence(last) != end.Value.Date) break;
                    string dayKey = CalendarPattern(date, end, item.IsWorking, item.WorkingTimes, token);
                    if (!legacyByPattern.TryGetValue(dayKey, out var matches) || matches.Count == 0) break;
                    var row = matches.Dequeue();
                    covered = last + 1;
                    rows.Add((source.Element(row)!, covered));
                    mirrored.Add(row);
                }
                if (rows.Count != 0) {
                    source.RecurrenceMirrors.Add(item, rows);
                    if (covered != item.Pattern.Count) source.PartialMirrors.Add(item);
                }
                continue;
            }
            string key = CalendarPattern(item.FromDate, item.ToDate, item.IsWorking, item.WorkingTimes, token);
            if (legacyByPattern.TryGetValue(key, out var queue) && queue.Count != 0) {
                var mirror = queue.Dequeue();
                calendar.Document.Source!.LegacyCalendarMirrors.Add(item, calendar.Document.Source.Element(mirror)!);
                for (int i = 0; i < item.WorkingTimes.Count; i++) {
                    token.ThrowIfCancellationRequested();
                    calendar.Document.Source.LegacyWorkingIntervals.Add(item.WorkingTimes[i], calendar.Document.Source.Element(mirror.WorkingTimes[i])!);
                }
                mirrored.Add(mirror);
            }
        }
        calendar.WeekDays.Items.RemoveAll(day => mirrored.Contains(day));
        ReadWorkWeeks(calendar, element, options, ref entities, token);
    }
    private static DayOfWeek? ParseDayType(XElement? element, bool allowLegacyException) {
        int? value = (int?)element;
        if (!value.HasValue) return null;
        if (value >= 1 && value <= 7) return (DayOfWeek)(value - 1);
        if (allowLegacyException && value == 0) return null;
        throw new InvalidDataException("Project XML calendar DayType must be " + (allowLegacyException ? "between 0 and 7." : "between 1 and 7."));
    }
    private static void ReadWorkingTimes(ProjectCollection<ProjectWorkingInterval> intervals, XElement element, ProjectDocument document,
        ProjectLoadOptions options, ref int entities, CancellationToken token) {
        foreach (var time in Children(element, "WorkingTimes", "WorkingTime")) {
            token.ThrowIfCancellationRequested(); CheckEntities(++entities, options);
            var item = intervals.Add(); Attach(document, item, time);
            item.From = time.Element(time.Name.Namespace + "FromTime") is XElement from ? ProjectXmlValue.ParseClock(from.Value) : (TimeSpan?)null;
            item.To = time.Element(time.Name.Namespace + "ToTime") is XElement to ? ProjectXmlValue.ParseClock(to.Value) : (TimeSpan?)null;
        }
    }
    private static XElement WriteCalendar(ProjectCalendar calendar, ProjectDocument document, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        var node = NewNode(document, calendar, "Calendar");
        void Field(string name, string? value) => ProjectXmlFields.Apply(document, calendar, node, name, value, CalendarOrder);
        Field("UID", ProjectXmlValue.Integer(calendar.Uid)); Field("Name", calendar.Name);
        Field("GUID", ProjectXmlValue.Identifier(calendar.Guid));
        Field("IsBaseCalendar", ProjectXmlValue.Boolean(calendar.IsBaseCalendar));
        Field("BaseCalendarUID", ProjectXmlValue.Integer(calendar.BaseCalendar?.Uid ?? calendar.SourceBaseCalendarUid ?? (calendar.IsBaseCalendar == true ? -1 : (int?)null)));
        ReplaceContainer(node, "WeekDays", "WeekDay", calendar.WeekDays.Select(day => {
            token.ThrowIfCancellationRequested();
            var result = NewNode(document, day, "WeekDay");
            ProjectXmlFields.Apply(document, day, result, "DayType", ProjectXmlValue.Integer(day.Day.HasValue ? (int)day.Day.Value + 1 : day.FromDate.HasValue ? 0 : (int?)null), DayOrder);
            ProjectXmlFields.Apply(document, day, result, "DayWorking", ProjectXmlValue.Boolean(day.IsWorking), DayOrder);
            WritePeriod(document, day, result, day.FromDate, day.ToDate, DayOrder);
            ReplaceContainer(result, "WorkingTimes", "WorkingTime", day.WorkingTimes.Select(t => WriteWorkingTime(t, document, token)), DayOrder);
            return result;
        }).Concat(calendar.Exceptions.Where(e => document.Source?.LegacyCalendarMirrors.ContainsKey(e) == true).Select(exception => {
            token.ThrowIfCancellationRequested();
            var result = new XElement(document.Source!.LegacyCalendarMirrors[exception]);
            ProjectXmlFields.Apply(document, exception, result, "DayWorking", ProjectXmlValue.Boolean(exception.IsWorking), DayOrder);
            WritePeriod(document, exception, result, exception.FromDate, exception.ToDate, DayOrder);
            ReplaceContainer(result, "WorkingTimes", "WorkingTime", exception.WorkingTimes.Select(t => WriteWorkingTime(t, document, token, legacy: true)), DayOrder);
            return result;
        })).Concat(calendar.Exceptions.SelectMany(exception =>
            document.Source != null && document.Source.RecurrenceMirrors.TryGetValue(exception, out var rows)
                ? rows.Take(exception.RetainedMirrorCount).Select(row => new XElement(row.Row)) : Enumerable.Empty<XElement>())), CalendarOrder);
        ReplaceContainer(node, "Exceptions", "Exception", calendar.Exceptions.Select(exception => {
            token.ThrowIfCancellationRequested();
            var result = NewNode(document, exception, "Exception");
            ProjectXmlFields.Apply(document, exception, result, "Name", exception.Name, ExceptionOrder);
            ProjectXmlFields.Apply(document, exception, result, "DayWorking", ProjectXmlValue.Boolean(exception.IsWorking), ExceptionOrder);
            WritePeriod(document, exception, result, exception.FromDate, exception.ToDate, ExceptionOrder);
            if (exception.PatternReplaced) {
                foreach (string field in ExceptionOrder)
                    if (field is not ("TimePeriod" or "Name" or "DayWorking" or "WorkingTimes"))
                        result.Elements(result.Name.Namespace + field).Remove();
            }
            if (exception.PatternReplaced || document.Source?.Element(exception) == null) {
                void Number(string name, int number) => ProjectXmlFields.Apply(document, exception, result, name, ProjectXmlValue.Integer(number), ExceptionOrder);
                Number("Type", exception.Pattern?.Type ?? 1);
                Number("EnteredByOccurrences", exception.Pattern == null ? 0 : 1);
                if (exception.Pattern is { } pattern) {
                    Number("Occurrences", pattern.Count);
                    if (pattern.Type is 2 or 3) Number("Month", pattern.Month);
                    else Number("Period", pattern.Period);
                    if (pattern.Type == 6) Number("DaysOfWeek", pattern.Mask);
                    else if (pattern.Type is 2 or 4) Number("MonthDay", pattern.Day);
                    else {
                        Number("MonthItem", pattern.Item);
                        Number("MonthPosition", pattern.Position);
                    }
                }
            }
            ReplaceContainer(result, "WorkingTimes", "WorkingTime", exception.WorkingTimes.Select(t => WriteWorkingTime(t, document, token)), ExceptionOrder);
            return result;
        }), CalendarOrder);
        WriteWorkWeeks(calendar, node, token);
        return node;
    }
    private static void WritePeriod(ProjectDocument document, ProjectObject model, XElement result, DateTime? from, DateTime? to, string[] order) {
        var period = result.Element(result.Name.Namespace + "TimePeriod");
        if (period == null && (from.HasValue || to.HasValue)) {
            period = new XElement(result.Name.Namespace + "TimePeriod"); ProjectXmlFields.Insert(result, period, order);
        }
        if (period != null) {
            ProjectXmlFields.Apply(document, model, period, "FromDate", ProjectXmlValue.Date(from), new[] { "FromDate", "ToDate" });
            ProjectXmlFields.Apply(document, model, period, "ToDate", ProjectXmlValue.Date(to), new[] { "FromDate", "ToDate" });
        }
    }
    private static XElement WriteWorkingTime(ProjectWorkingInterval interval, ProjectDocument document, CancellationToken token, bool legacy = false) {
        token.ThrowIfCancellationRequested();
        var result = legacy && document.Source != null && document.Source.LegacyWorkingIntervals.TryGetValue(interval, out var original)
            ? new XElement(original) : NewNode(document, interval, "WorkingTime");
        var order = new[] { "FromTime", "ToTime" };
        ProjectXmlFields.Apply(document, interval, result, "FromTime", ProjectXmlValue.Clock(interval.From), order);
        ProjectXmlFields.Apply(document, interval, result, "ToTime", ProjectXmlValue.Clock(interval.To), order);
        return result;
    }

    private static void ReadDependency(ProjectDependency link, XElement element) {
        var ns = element.Name.Namespace;
        link.Type = element.Element(ns + "Type") is XElement type ? (ProjectDependencyType?)ProjectXmlValue.ParseInt(type.Value) : null;
        link.CrossProject = (bool?)element.Element(ns + "CrossProject");
        link.CrossProjectName = (string?)element.Element(ns + "CrossProjectName");
        int? format = (int?)element.Element(ns + "LagFormat");
        decimal? raw = element.Element(ns + "LinkLag") is XElement lag ? ProjectXmlValue.ParseNumber(lag.Value) : (decimal?)null;
        if (raw.HasValue) {
            if (format == 19 || format == 20 || format == 51 || format == 52) {
                link.LagPercent = raw.Value; link.LagPercentIsElapsed = format == 20 || format == 52; link.LagPercentIsEstimated = format >= 51;
            }
            else link.Lag = ProjectXmlValue.ParseDuration(ProjectXmlValue.Span(ProjectXmlValue.MinutesToSpan(raw.Value / 10)), format, link.Document);
        }
    }
    private static XElement WriteDependency(ProjectDependency link, ProjectDocument document, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        var node = NewNode(document, link, "PredecessorLink");
        var order = "PredecessorUID Type CrossProject CrossProjectName LinkLag LagFormat".Split(' ');
        void Field(string name, string? value) => ProjectXmlFields.Apply(document, link, node, name, value, order);
        Field("PredecessorUID", ProjectXmlValue.Integer(link.Predecessor?.Uid ?? link.SourcePredecessorUid));
        Field("Type", ProjectXmlValue.Integer(link.Type.HasValue ? (int?)link.Type.Value : null));
        Field("CrossProject", ProjectXmlValue.Boolean(link.CrossProject)); Field("CrossProjectName", link.CrossProjectName);
        decimal? rawLag = DependencyLag(link, document);
        Field("LinkLag", rawLag.HasValue ? ProjectXmlValue.Number(decimal.Round(rawLag.Value, 0, MidpointRounding.AwayFromZero)) : null);
        Field("LagFormat", link.LagPercent.HasValue ? ProjectXmlValue.Integer(link.PercentageLagFormat) : link.Lag.HasValue ? ProjectXmlValue.Integer(ProjectXmlValue.DurationFormat(link.Lag.Value)) : null);
        return node;
    }
    internal static decimal? DependencyLag(ProjectDependency link, ProjectDocument document) => link.LagPercent ??
        (link.Lag.HasValue ? ProjectTimeUnits.ScaledMinutes(link.Lag.Value, document.Settings, 10) : (decimal?)null);
}
