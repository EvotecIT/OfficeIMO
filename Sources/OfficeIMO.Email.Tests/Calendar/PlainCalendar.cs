using System.Globalization;
using System.Net;
using System.Text.RegularExpressions;

namespace OfficeIMO.Email.Tests;

/// <summary>
/// A second, simple reading of iCalendar text that shares no code with the library. It lists every occurrence of an item with
/// what a calendar would show for it, so two calendars can be compared by what they mean.
/// </summary>
internal sealed class PlainCalendar {
    private static readonly DateTime Horizon = new DateTime(2031, 1, 1);
    private static readonly string[] Days = { "SU", "MO", "TU", "WE", "TH", "FR", "SA" };
    /// <summary>What a calendar program writes for its own use.</summary>
    private static readonly HashSet<string> Ignored = new HashSet<string> { "DTSTAMP", "CREATED", "LAST-MODIFIED", "RELATED-TO" };
    /// <summary>Where a service puts the link to an online meeting. Only the link matters, wherever people find it afterwards.</summary>
    private static readonly HashSet<string> LinkNames = new HashSet<string> {
        "URL", "CONFERENCE", "X-GOOGLE-CONFERENCE", "X-MICROSOFT-SKYPETEAMSMEETINGURL", "X-MICROSOFT-ONLINEMEETINGCONFLINK", "X-MICROSOFT-ONLINEMEETINGINFORMATION", "X-ALT-DESC"
    };
    private static readonly HashSet<string> Times = new HashSet<string> { "DTSTART", "DTEND", "DUE", "DURATION", "RRULE", "RDATE", "EXDATE" };

    private readonly Component _root;
    private readonly Component _item;
    private readonly Component[] _changes;
    private readonly Dictionary<string, Zone> _zones = new Dictionary<string, Zone>();

    internal PlainCalendar(string text) {
        _root = Component.Parse(text);
        Component[] items = _root.Components.Where(value => value.Name is "VEVENT" or "VTODO").ToArray();
        _item = items.FirstOrDefault(value => value["RECURRENCE-ID"] == null) ?? items[0];
        foreach (Component zone in _root.Components.Where(value => value.Name == "VTIMEZONE")) _zones[zone["TZID"]!.Value] = new Zone(zone);
        // Of several versions of one change the latest counts.
        _changes = items.Where(value => value != _item && value.Name == _item.Name && value["RECURRENCE-ID"] != null)
            .GroupBy(value => Read(value["RECURRENCE-ID"]!) is { IsDate: false } id ? id.Utc.Ticks : Read(value["RECURRENCE-ID"]!).Local.Ticks)
            .Select(group => group.OrderBy(value => int.Parse(value["SEQUENCE"]?.Value ?? "0")).Last()).ToArray();
    }

    /// <summary>What people can read in the item, with the markup a service writes into it taken out.</summary>
    internal string[] Texts => _changes.Concat(new[] { _item }).SelectMany(value => value.Properties).Where(value => value.Name is "DESCRIPTION" or "X-ALT-DESC")
        .Select(value => ReadMarkup(Unescape(value.Value))).Where(value => value.Length > 0).ToArray();

    /// <summary>Every link of the item, in a text or as a property of its own.</summary>
    internal string[] Links => _changes.Concat(new[] { _item }).SelectMany(value => value.Properties).Where(value => value.Name is "DESCRIPTION" or "LOCATION" || LinkNames.Contains(value.Name))
        .SelectMany(value => FindLinks(Unescape(value.Value))).Distinct().ToArray();

    internal static string ReadMarkup(string text) => string.Join(" ", WebUtility.HtmlDecode(Regex.Replace(text, "</?(?:a|b|br|p)(?: [^>]*)?>", " ", RegexOptions.IgnoreCase))
        .Split(new[] { ' ', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries));

    internal static IEnumerable<string> FindLinks(string text) => Regex.Matches(WebUtility.HtmlDecode(text), "https?://[^\\s\"'<>]+").Cast<Match>().Select(value => value.Value.TrimEnd('.', ','))
        .Select(value => Regex.Replace(value, "^(https?://[^/?#]+)/$", "$1"));

    /// <summary>Lists the times of a series that Outlook repeats at a clock time, or the ones this calendar has.</summary>
    internal string[] ListTimes(IEnumerable<DateTime>? starts = null, TimeSpan length = default) => (starts == null
            ? Expand().Select(value => (value.Start!.Value.Utc, value.End!.Value.Utc))
            : starts.Select(value => FromLocal(value, _zones.Values.SingleOrDefault())).Select(value => (value.Utc, EndOnClock(value, length).Utc)))
        .Select(value => value.Item1.ToString("s") + " " + value.Item2.ToString("s")).ToArray();

    private static Moment EndOnClock(Moment start, TimeSpan length) => FromLocal(Create(start.Utc, start.Zone).Local + length, start.Zone);

    private bool IsEvent => _item.Name == "VEVENT";
    /// <summary>The extensions of this calendar and the people it always names. The other one may have more of them.</summary>
    private IEnumerable<string> OwnNames {
        get {
            Property[] properties = _root.Components.SelectMany(value => value.Properties).ToArray();
            return properties.Where(value => value.Name.StartsWith("X-") || value.Name == "UID" && value.Value.Trim().Length > 0).Select(value => value.Name).Concat(properties.Where(value => value.Name is "ORGANIZER" or "ATTENDEE")
                .GroupBy(value => value.Value).Where(group => group.All(value => value.Parameters.ContainsKey("CN"))).Select(group => group.Key));
        }
    }

    /// <summary>
    /// Lists the occurrences. What an adjustment of the conversion announces is left out on both sides, except that the source
    /// is read with the ends Outlook gives its occurrences.
    /// </summary>
    internal string[] Describe(PlainCalendar source, ICollection<string> notes) {
        bool hasText = !notes.Contains("EMAIL_CALENDAR_TEXT_FROM_MESSAGE"), followsClock = this == source && notes.Contains("EMAIL_CALENDAR_SERIES_END_FOLLOWS_CLOCK"),
            hasReminders = !notes.Contains("EMAIL_CALENDAR_REMINDER_IGNORES_CLOCK_CHANGE"), hasDates = !notes.Contains("EMAIL_CALENDAR_TASK_TIME_BECOMES_DATE");
        var names = new HashSet<string>(source.OwnNames);
        var rows = new List<string>();
        foreach (Occurrence value in Expand()) {
            Component change = value.Component;
            IEnumerable<Property> properties = change == _item ? _item.Properties : change.Properties.Concat(_item.Properties.Where(series => !IsReplaced(series, change)))
                .ToArray();
            Moment? end = followsClock && change == _item && value is { IsDate: false, Start: Moment start, End: Moment exact } && HasExactLength ? EndOnClock(start, exact.Utc - start.Utc) : value.End;
            rows.Add(string.Join(" | ", new[] {
                Format(value.Start, hasDates), Format(end, hasDates),
                hasReminders ? string.Join(",", change.Components.Where(alarm => alarm.Name == "VALARM").Select(alarm => Remind(alarm, value)).OrderBy(text => text, StringComparer.Ordinal)) : "",
                string.Join("; ", DescribeProperties(properties.Where(property => property.Name != "SEQUENCE").ToArray(), names, hasText).OrderBy(text => text, StringComparer.Ordinal))
            }));
        }
        string other = string.Join(",", _root.Components.Where(value => value.Name is not ("VEVENT" or "VTODO" or "VTIMEZONE")).Concat(
            _changes.Concat(new[] { _item }).SelectMany(value => value.Components).Where(value => value.Name != "VALARM")).Select(value => value.Name));
        string method = _root["METHOD"]?.Value ?? "PUBLISH";
        // The revision is one of the whole series in Outlook.
        string revision = _item["SEQUENCE"] is Property sequence && sequence.Value != "0" ? " revision " + sequence.Value : "";
        return new[] { method + " " + other + revision + (_item["RECURRENCE-ID"] is Property id ? " " + Format(Read(id), true) + string.Concat(id.Parameters.Where(value => value.Key == "RANGE")) : "") +
            string.Concat(_changes.Where(value => value["RECURRENCE-ID"]!.Parameters.ContainsKey("RANGE")).Select(value => " RANGE")) }
            .Concat(rows.OrderBy(value => value, StringComparer.Ordinal)).ToArray();
    }

    private bool HasExactLength => _item["DURATION"] is not Property duration || duration.Value.IndexOf('D') < 0 && duration.Value.IndexOf('W') < 0;

    private static bool IsReplaced(Property series, Component change) => change.Properties.Any(own => own.Name == series.Name ||
        IsBusy(own.Name) && IsBusy(series.Name)) || series.Name == "RECURRENCE-ID";

    private static bool IsBusy(string name) => name is "STATUS" or "TRANSP" or "X-MICROSOFT-CDO-BUSYSTATUS";

    private IEnumerable<string> DescribeProperties(Property[] properties, HashSet<string> known, bool hasText) {
        string? busy = Find("X-MICROSOFT-CDO-BUSYSTATUS")?.Value, status = Find("STATUS")?.Value, organizer = Find("ORGANIZER")?.Value.ToUpperInvariant();
        if (IsEvent) {
            yield return "busy " + (busy ?? (Find("TRANSP")?.Value == "TRANSPARENT" ? "FREE" : status == "TENTATIVE" ? "TENTATIVE" : "BUSY"));
            if (status == "TENTATIVE" || busy == "TENTATIVE") yield return "tentative";
            if (status == "CANCELLED" && _root["METHOD"]?.Value != "CANCEL") yield return "cancelled";
        } else if (status != null && status != "NEEDS-ACTION") {
            yield return "status " + status;
        }
        foreach (Property property in properties) {
            string value = property.Value;
            if (Ignored.Contains(property.Name) || LinkNames.Contains(property.Name) || property.Name == "UID" && !known.Contains("UID") || Times.Contains(property.Name) || IsBusy(property.Name) ||
                property.Name.StartsWith("X-") && !known.Contains(property.Name)) continue;
            switch (property.Name) {
                case "SUMMARY":
                case "DESCRIPTION":
                    if (hasText && value.Length > 0) yield return property.Name + " " + Unescape(value).Trim();
                    break;
                case "LOCATION":
                    if (value.Length > 0) yield return "LOCATION " + Unescape(value);
                    break;
                case "CLASS" when value == "PUBLIC":
                case "PRIORITY" when value is "5" or "0":
                case "PERCENT-COMPLETE" when value == "0":
                case "RECURRENCE-ID":
                    break;
                case "CATEGORIES":
                    foreach (string category in value.Split(',')) yield return "category " + category.ToUpperInvariant();
                    break;
                case "ORGANIZER":
                case "ATTENDEE":
                    string kind = property.Parameters.TryGetValue("CUTYPE", out string? type) && type != "INDIVIDUAL" ? type : "person";
                    string role = property.Parameters.TryGetValue("ROLE", out string? given) ? given : "REQ-PARTICIPANT";
                    if (role == "CHAIR" && value.ToUpperInvariant() == organizer || kind is "ROOM" or "RESOURCE" && role == "NON-PARTICIPANT") role = "REQ-PARTICIPANT";
                    yield return property.Name + " " + value.ToLowerInvariant() + " " + kind + " " + role + string.Concat(property.Parameters
                        .Where(parameter => parameter.Key is not ("CUTYPE" or "ROLE" or "CN") && parameter.Value is not ("NEEDS-ACTION" or "FALSE"))
                        .OrderBy(parameter => parameter.Key, StringComparer.Ordinal).Select(parameter => " " + parameter.Key + "=" + parameter.Value.ToLowerInvariant()));
                    if (property.Parameters.TryGetValue("CN", out string? name) && known.Contains(value)) yield return property.Name + " " + value.ToLowerInvariant() + " is " + name;
                    break;
                case "COMPLETED":
                    yield return "COMPLETED " + Format(Read(property), true);
                    break;
                default:
                    yield return property.Name + " " + value;
                    break;
            }
        }

        Property? Find(string name) => properties.FirstOrDefault(property => property.Name == name);
    }

    private string Remind(Component alarm, Occurrence occurrence) {
        Property trigger = alarm["TRIGGER"]!;
        string extra = string.Concat(alarm.Properties.Where(value => value.Name is not ("ACTION" or "TRIGGER" or "DESCRIPTION" or "UID")).Select(value => " " + value.Name));
        if (trigger.Value.EndsWith("Z")) return alarm["ACTION"]!.Value + " " + Format(Read(trigger), true) + extra;
        Moment start = occurrence.Start ?? occurrence.End ?? Create(new DateTime(2026, 1, 1), null);
        Moment from = trigger.Parameters.TryGetValue("RELATED", out string? related) && related == "END" ? occurrence.End ?? start : start;
        return alarm["ACTION"]!.Value + " " + Format(Add(Create(from.IsDate ? from.Local : from.Utc, from.Zone), trigger.Value), true) + extra;
    }

    /// <summary>One occurrence. A task can be without a start or due time.</summary>
    private sealed class Occurrence {
        internal Occurrence(Component component, Moment? start, Moment? end) {
            Component = component;
            Start = start;
            End = end;
        }

        internal Component Component { get; }
        internal Moment? Start { get; }
        internal Moment? End { get; }
        internal bool IsDate => (Start ?? End)?.IsDate == true;
    }

    private IEnumerable<Occurrence> Expand() {
        if (_item["DTSTART"] == null) {
            yield return new Occurrence(_item, null, _item["DUE"] == null ? null : Read(_item["DUE"]!));
            yield break;
        }
        Moment first = Read(_item["DTSTART"]!);
        var starts = new List<Moment> { first };
        if (_item["RRULE"] is Property rule) starts = Repeat(first, rule.Value).ToList();
        starts.AddRange(ReadMany("RDATE"));
        Moment[] excluded = ReadMany("EXDATE").ToArray();
        Dictionary<long, Component> changes = _changes.ToDictionary(value => Key(Read(value["RECURRENCE-ID"]!)));
        foreach (Moment start in starts.GroupBy(Key).Select(group => group.First())) {
            // An occurrence that is described anew takes place, also when the series leaves it out.
            if (!changes.TryGetValue(Key(start), out Component? change)) {
                if (!excluded.Any(value => Key(value) == Key(start))) yield return new Occurrence(_item, start, End(_item, start, first));
            } else if (change["STATUS"]?.Value != "CANCELLED") {
                Moment own = change["DTSTART"] is Property moved ? Read(moved) : start;
                bool hasLength = change["DTSTART"] != null || change["DTEND"] != null || change["DUE"] != null || change["DURATION"] != null;
                yield return new Occurrence(change, own, hasLength ? End(change, own, own) : End(_item, start, first));
            }
        }

        long Key(Moment value) => first.IsDate ? value.Local.Date.Ticks : value.Utc.Ticks;

        IEnumerable<Moment> ReadMany(string name) => _item.Properties.Where(value => value.Name == name)
            .SelectMany(property => property.Value.Split(',').Select(value => Read(new Property(name, property.Parameters, value))));
    }

    private Moment? End(Component component, Moment start, Moment first) {
        if ((component["DTEND"] ?? component["DUE"]) is Property end) {
            Moment value = Read(end);
            return start.IsDate ? new Moment(true, default, start.Local + (value.Local - first.Local), null) : Create(start.Utc + (value.Utc - first.Utc), start.Zone);
        }
        if (component["DURATION"] is Property duration) return Add(start, duration.Value);
        return !IsEvent ? null : start.IsDate ? new Moment(true, default, start.Local.AddDays(1), null) : start;
    }

    /// <summary>Weeks and days follow the clock, and the rest is exact.</summary>
    private static Moment Add(Moment value, string duration) {
        int sign = duration[0] == '-' ? -1 : 1, days = 0, number = 0;
        TimeSpan exact = TimeSpan.Zero;
        foreach (char character in duration.TrimStart('+', '-')) {
            if (char.IsDigit(character)) { number = number * 10 + character - '0'; continue; }
            if (character == 'W') days += number * 7;
            else if (character == 'D') days += number;
            else if (character == 'H') exact += TimeSpan.FromHours(number);
            else if (character == 'M') exact += TimeSpan.FromMinutes(number);
            else if (character == 'S') exact += TimeSpan.FromSeconds(number);
            number = 0;
        }
        if (value.IsDate) return new Moment(true, default, value.Local.AddDays(sign * (days + exact.Days)), null);
        DateTime utc = days == 0 ? value.Utc : value.Zone == null ? value.Utc.AddDays(sign * days) : value.Zone.ToUtc(value.Local.AddDays(sign * days));
        return Create(utc + new TimeSpan(sign * exact.Ticks), value.Zone);
    }

    internal static IEnumerable<DateTime> FindDates(DateTime start, string rule) => Repeat(new Moment(false, start, start, null), rule).Select(value => value.Local);

    private static IEnumerable<Moment> Repeat(Moment first, string rule) {
        Dictionary<string, string> parts = rule.Split(';').ToDictionary(value => value.Split('=')[0], value => value.Split('=')[1]);
        int interval = parts.TryGetValue("INTERVAL", out string? step) ? int.Parse(step) : 1, count = parts.TryGetValue("COUNT", out string? limit) ? int.Parse(limit) : int.MaxValue;
        string? until = parts.TryGetValue("UNTIL", out string? last) ? last : null;
        yield return first; // The first occurrence counts, whether the rule gives it or not.
        int found = 1;
        for (int period = 0; ; period += interval) {
            DateTime begin = PeriodStart(period);
            if (begin >= Horizon) yield break;
            IEnumerable<DateTime> days = PeriodDays(begin).Distinct().OrderBy(value => value);
            if (parts.TryGetValue("BYSETPOS", out string? positions)) {
                DateTime[] all = days.ToArray();
                days = positions.Split(',').Select(int.Parse).Select(value => value > 0 ? value - 1 : all.Length + value).Where(value => value >= 0 && value < all.Length).Select(value => all[value]).OrderBy(value => value);
            }
            foreach (DateTime day in days.Where(value => value > first.Local.Date)) {
                Moment next = first.IsDate ? new Moment(true, default, day, null) : FromLocal(day + first.Local.TimeOfDay, first.Zone);
                if (found >= count || day >= Horizon || until != null && IsAfter(next, until)) yield break;
                found++;
                yield return next;
            }
        }

        bool IsAfter(Moment value, string text) => text.Length == 8 || value.IsDate ? value.Local.Date > ReadDate(text.Substring(0, 8))
            : (text.EndsWith("Z") ? value.Utc : value.Local) > ReadTime(text);

        DateTime PeriodStart(int index) {
            DateTime day = first.Local.Date;
            switch (parts["FREQ"]) {
                case "DAILY": return day.AddDays(index);
                case "WEEKLY":
                    int weekStart = Array.IndexOf(Days, parts.TryGetValue("WKST", out string? name) ? name : "MO");
                    return day.AddDays(index * 7 - ((int)day.DayOfWeek - weekStart + 7) % 7);
                case "MONTHLY": return new DateTime(day.Year, day.Month, 1).AddMonths(index);
                default: return new DateTime(day.Year + index, 1, 1);
            }
        }

        IEnumerable<DateTime> PeriodDays(DateTime begin) {
            string frequency = parts["FREQ"];
            bool hasDays = parts.TryGetValue("BYDAY", out string? dayText), hasMonthDays = parts.TryGetValue("BYMONTHDAY", out string? monthDayText), hasMonths = parts.TryGetValue("BYMONTH", out string? monthText);
            string[] weekDays = dayText?.Split(',') ?? new string[0];
            int[] monthDays = monthDayText?.Split(',').Select(int.Parse).ToArray() ?? new int[0], months = monthText?.Split(',').Select(int.Parse).ToArray() ?? new int[0];
            DateTime end = frequency == "DAILY" ? begin.AddDays(1) : frequency == "WEEKLY" ? begin.AddDays(7) : frequency == "MONTHLY" ? begin.AddMonths(1) : begin.AddYears(1);
            for (DateTime day = begin; day < end; day = day.AddDays(1)) {
                if (hasMonths && !months.Contains(day.Month)) continue;
                int length = DateTime.DaysInMonth(day.Year, day.Month);
                if (hasMonthDays && !monthDays.Any(value => (value > 0 ? value : length + 1 + value) == day.Day)) continue;
                if (hasDays && !weekDays.Any(value => MatchesDay(value, day, frequency == "YEARLY" && !hasMonths))) continue;
                if (!hasDays && !hasMonthDays) {
                    if (frequency == "WEEKLY" && day.DayOfWeek != first.Local.DayOfWeek) continue;
                    if (frequency is "MONTHLY" or "YEARLY" && day.Day != first.Local.Day) continue;
                    if (frequency == "YEARLY" && !hasMonths && day.Month != first.Local.Month) continue;
                }
                yield return day;
            }
        }

        static bool MatchesDay(string text, DateTime day, bool ofYear) {
            if (Days[(int)day.DayOfWeek] != text.Substring(text.Length - 2)) return false;
            if (text.Length == 2) return true;
            int position = int.Parse(text.Substring(0, text.Length - 2)), index = ofYear ? day.DayOfYear : day.Day,
                length = ofYear ? new DateTime(day.Year, 12, 31).DayOfYear : DateTime.DaysInMonth(day.Year, day.Month);
            return position > 0 ? (index - 1) / 7 + 1 == position : (length - index) / 7 + 1 == -position;
        }
    }

    /// <summary>A date, or an instant with the clock it is written in.</summary>
    private readonly struct Moment {
        internal Moment(bool isDate, DateTime utc, DateTime local, Zone? zone) {
            IsDate = isDate;
            Utc = utc;
            Local = local;
            Zone = zone;
        }

        internal bool IsDate { get; }
        internal DateTime Utc { get; }
        internal DateTime Local { get; }
        internal Zone? Zone { get; }
    }

    private static Moment Create(DateTime utc, Zone? zone) => new Moment(false, utc, zone == null ? utc : utc + zone.GetOffset(utc), zone);
    private static Moment FromLocal(DateTime local, Zone? zone) => new Moment(false, zone == null ? local : zone.ToUtc(local), local, zone);
    private static string Format(Moment? value, bool showsDates) => value is not Moment moment ? "-"
        : moment.IsDate && showsDates ? moment.Local.ToString("yyyyMMdd") : (moment.IsDate ? moment.Local : moment.Utc).ToString("yyyyMMdd'T'HHmmss");
    private static DateTime ReadDate(string value) => DateTime.ParseExact(value, "yyyyMMdd", CultureInfo.InvariantCulture);
    private static DateTime ReadTime(string value) => DateTime.ParseExact(value.TrimEnd('Z'), "yyyyMMdd'T'HHmmss", CultureInfo.InvariantCulture);
    private static string Unescape(string value) => value.Replace("\\n", "\n").Replace("\\,", ",").Replace("\\;", ";").Replace("\\\\", "\\");

    private Moment Read(Property property) {
        if (property.Value.Length == 8) return new Moment(true, default, ReadDate(property.Value), null);
        DateTime value = ReadTime(property.Value);
        return property.Parameters.TryGetValue("TZID", out string? id) ? FromLocal(value, _zones[id]) : new Moment(false, value, value, null);
    }

    private sealed class Zone {
        private readonly (DateTime Utc, TimeSpan From, TimeSpan To)[] _changes;

        internal Zone(Component component) {
            _changes = component.Components.SelectMany(rule => {
                TimeSpan from = ReadOffset(rule["TZOFFSETFROM"]!.Value), to = ReadOffset(rule["TZOFFSETTO"]!.Value);
                DateTime start = ReadTime(rule["DTSTART"]!.Value);
                return Onsets(start, from, rule["RRULE"]?.Value).Concat(rule.Properties.Where(value => value.Name == "RDATE").Select(value => ReadTime(value.Value)))
                    .Select(value => (value - from, from, to));
            }).OrderBy(value => value.Item1).ToArray();
        }

        private static IEnumerable<DateTime> Onsets(DateTime start, TimeSpan from, string? rule) {
            yield return start;
            if (rule == null) yield break;
            Dictionary<string, string> parts = rule.Split(';').ToDictionary(value => value.Split('=')[0], value => value.Split('=')[1]);
            int month = int.Parse(parts["BYMONTH"]), position = int.Parse(parts["BYDAY"].Substring(0, parts["BYDAY"].Length - 2));
            DayOfWeek weekDay = (DayOfWeek)Array.IndexOf(Days, parts["BYDAY"].Substring(parts["BYDAY"].Length - 2));
            for (int year = start.Year; year <= Horizon.Year; year++) {
                DateTime[] days = Enumerable.Range(1, DateTime.DaysInMonth(year, month)).Select(day => new DateTime(year, month, day)).Where(day => day.DayOfWeek == weekDay).ToArray();
                DateTime onset = days[position > 0 ? position - 1 : days.Length + position] + start.TimeOfDay;
                if (parts.TryGetValue("UNTIL", out string? until) && onset - from > ReadTime(until)) yield break;
                if (onset > start) yield return onset;
            }
        }

        private static TimeSpan ReadOffset(string value) => new TimeSpan((value[0] == '-' ? -1 : 1) * new TimeSpan(int.Parse(value.Substring(1, 2)), int.Parse(value.Substring(3, 2)), 0).Ticks);

        internal TimeSpan GetOffset(DateTime utc) {
            TimeSpan result = _changes[0].From;
            foreach ((DateTime at, _, TimeSpan to) in _changes) {
                if (at > utc) break;
                result = to;
            }
            return result;
        }

        internal DateTime ToUtc(DateTime local) {
            DateTime[] matches = _changes.SelectMany(value => new[] { value.From, value.To }).Distinct().Select(offset => local - offset)
                .Where(utc => utc + GetOffset(utc) == local).OrderBy(utc => utc).ToArray();
            // Of a time shown twice the first counts, and a skipped time is read on the clock before.
            return matches.Length > 0 ? matches[0] : local - _changes.Last(value => value.Utc + value.From <= local && value.To > value.From).From;
        }
    }

    internal sealed class Property {
        internal Property(string name, Dictionary<string, string> parameters, string value) {
            Name = name;
            Parameters = parameters;
            Value = value;
        }

        internal string Name { get; }
        internal Dictionary<string, string> Parameters { get; }
        internal string Value { get; }
    }

    internal sealed class Component {
        private Component(string name) => Name = name;

        internal string Name { get; }
        internal List<Property> Properties { get; } = new List<Property>();
        internal List<Component> Components { get; } = new List<Component>();
        internal Property? this[string name] => Properties.FirstOrDefault(value => value.Name == name);

        internal static Component Parse(string text) {
            var open = new Stack<Component>();
            open.Push(new Component(""));
            foreach (string line in text.Replace("\r\n", "\n").Replace("\n ", "").Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries)) {
                bool isQuoted = false;
                int end = 0;
                while (line[end] != ':' || isQuoted) if (line[end++] == '"') isQuoted = !isQuoted;
                string[] head = line.Substring(0, end).Split(';');
                string value = line.Substring(end + 1);
                if (head[0] == "BEGIN") {
                    var component = new Component(value);
                    open.Peek().Components.Add(component);
                    open.Push(component);
                } else if (head[0] == "END") {
                    open.Pop();
                } else {
                    open.Peek().Properties.Add(new Property(head[0], head.Skip(1).ToDictionary(item => item.Split('=')[0], item => item.Substring(item.IndexOf('=') + 1).Trim('"')), value));
                }
            }
            return open.Pop().Components[0];
        }
    }
}
