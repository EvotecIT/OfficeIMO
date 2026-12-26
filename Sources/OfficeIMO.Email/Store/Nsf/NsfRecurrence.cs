namespace OfficeIMO.Email.Store;

/// <summary>Finds the rule behind a list of dates. Notes stores the dates of a repeating entry, and its rule only as a note.</summary>
internal static class NsfRecurrence {
    /// <summary>Most dates that a rule may have to leave out. Outlook stores each of them.</summary>
    private const int MaximumExcludedDates = 1000;
    private static readonly string[] Weekdays = { "SU", "MO", "TU", "WE", "TH", "FR", "SA" };

    /// <summary>
    /// Returns the rule that has all dates and the fewest others, which the entry has to exclude. Returns null when every rule
    /// has too many others.
    /// </summary>
    /// <param name="dates">At least two different dates in ascending order.</param>
    /// <param name="excluded">Dates of the rule on which the entry does not take place.</param>
    /// <param name="cancellationToken">Cancels the search.</param>
    internal static string? Find(IReadOnlyList<DateTime> dates, out IReadOnlyList<DateTime> excluded, CancellationToken cancellationToken) {
        string? best = null;
        List<DateTime>? fewest = null;
        foreach (string candidate in Candidates(dates)) {
            List<DateTime>? others = FindOthers(candidate, dates, fewest == null ? MaximumExcludedDates : fewest.Count - 1, cancellationToken);
            if (others == null) continue;
            best = candidate;
            fewest = others;
            if (others.Count == 0) break;
        }
        excluded = fewest ?? new List<DateTime>();
        return best == null ? null : best + ";COUNT=" + Format(dates.Count + excluded.Count);
    }

    private static List<DateTime>? FindOthers(string rule, IReadOnlyList<DateTime> dates, int maximum, CancellationToken cancellationToken) {
        var others = new List<DateTime>();
        var budget = new IcsExpansionBudget(1_000_000, cancellationToken);
        int next = 1;
        foreach (DateTime date in new IcsRecurrencePattern(IcsRecurrenceRule.Parse(rule), dates[0])
                     .Enumerate(dates[0], dates[dates.Count - 1].AddTicks(1), budget)) {
            if (date == dates[next]) {
                if (++next == dates.Count) return others;
            } else if (date > dates[next] || others.Count == maximum) {
                return null;
            } else {
                others.Add(date);
            }
        }
        return null;
    }

    private static IEnumerable<string> Candidates(IReadOnlyList<DateTime> dates) {
        DateTime first = dates[0];
        int days = Step(dates.Select(Day));
        if (days == 1) yield return "FREQ=DAILY";

        string weekdays = string.Join(",", dates.Select(date => (int)date.DayOfWeek).Distinct().OrderBy(day => day).Select(day => Weekdays[day]));
        // The calendar begins on a Monday. With several weekdays the start of the week decides which of them are together.
        (int Interval, string Rule)[] weekly = (weekdays.Length == 2 ? new[] { 0 } : new[] { 0, 1 }).Select(shift => {
            int weeks = Step(dates.Select(date => (Day(date) + shift) / 7));
            return (weeks, "FREQ=WEEKLY" + Interval(weeks) + ";WKST=" + (shift == 0 ? "MO" : "SU") + ";BYDAY=" + weekdays);
        }).ToArray();
        // The same day of some months can be four or more weeks apart each time. Those are more likely meant as months.
        foreach ((int weeks, string rule) in weekly) if (weeks < 4) yield return rule;

        int months = Step(dates.Select(date => date.Year * 12 + date.Month));
        if (months > 0) {
            string period = months % 12 == 0 ? "FREQ=YEARLY" + Interval(months / 12) + ";BYMONTH=" + Format(first.Month) : "FREQ=MONTHLY" + Interval(months);
            // Outlook takes the last day of a month that is too short, so such a rule must not reach one.
            int periods = ((dates[dates.Count - 1].Year - first.Year) * 12 + dates[dates.Count - 1].Month - first.Month) / months + 1;
            if (dates.All(date => date.Day == first.Day) && (first.Day <= 28 || periods == dates.Count)) yield return period + ";BYMONTHDAY=" + Format(first.Day);
            if (dates.All(date => date.Day == DateTime.DaysInMonth(date.Year, date.Month))) yield return period + ";BYMONTHDAY=-1";
            if (dates.All(date => date.DayOfWeek == first.DayOfWeek)) {
                int week = (first.Day + 6) / 7;
                string weekday = ";BYDAY=" + Weekdays[(int)first.DayOfWeek] + ";BYSETPOS=";
                if (week < 5 && dates.All(date => (date.Day + 6) / 7 == week)) yield return period + weekday + Format(week);
                if (dates.All(date => date.Day + 7 > DateTime.DaysInMonth(date.Year, date.Month))) yield return period + weekday + "-1";
            }
        }
        foreach ((int weeks, string rule) in weekly) if (weeks >= 4) yield return rule;
        if (days > 1) yield return "FREQ=DAILY" + Interval(days);
    }

    private static int Day(DateTime date) => (int)(date.Ticks / TimeSpan.TicksPerDay);

    /// <summary>Greatest step that reaches all values from the first one, or zero when they are the same.</summary>
    private static int Step(IEnumerable<int> values) {
        int? first = null;
        int step = 0;
        foreach (int value in values) {
            first ??= value;
            int distance = value - first.Value;
            while (distance != 0) (step, distance) = (distance, step % distance);
        }
        return step;
    }

    private static string Interval(int value) => value > 1 ? ";INTERVAL=" + Format(value) : string.Empty;

    private static string Format(int value) => value.ToString(CultureInfo.InvariantCulture);
}
