namespace OfficeIMO.Access {
    public sealed partial class AccessExpression {
        private static readonly DateTime AutomationEpoch = new(1899, 12, 30);

        // A negative OLE date subtracts the fractional part of the day. Compare
        // whole days first and retain sub-millisecond precision for supplied values.
        internal static int CompareDates(DateTime left, DateTime right) {
            int day = left.Date.CompareTo(right.Date);
            if (day != 0) return day;
            return left < AutomationEpoch ? right.CompareTo(left) : left.CompareTo(right);
        }

        private static DateTime DateSerial(object? year, object? month, object? day) {
            if (year is not int y || y is < 1000 or > 9999 || month is not int m || m is < short.MinValue or > short.MaxValue ||
                day is not int d || d is < short.MinValue or > short.MaxValue)
                throw new NotSupportedException("DateSerial requires a four-digit year and integer month and day in the Int16 range.");
            // Normalize from day one so month-end clipping cannot precede day overflow.
            return RequireDate(new DateTime(y, 1, 1).AddMonths(m - 1).AddDays(d - 1));
        }

        private static DateTime TimeSerial(object? hour, object? minute, object? second) {
            if (hour is not int h || h is < 0 or > short.MaxValue || minute is not int m || m is < 0 or > short.MaxValue ||
                second is not int s || s is < 0 or > short.MaxValue)
                throw new NotSupportedException("TimeSerial requires nonnegative Int16 components.");
            return AutomationEpoch.AddSeconds(h * 3600 + m * 60 + s);
        }

        private static DateTime RequireDate(DateTime value) => value.Year >= 100 ? value :
            throw new OverflowException("An Access date must be in year 100 or later.");

        private static DateTime? DateAdd(object? interval, object? count, object? value) {
            if (value == null) return null;
            if (count is not int n || value is not DateTime date)
                throw new NotSupportedException("DateAdd requires an integer offset and a date.");
            RequireDate(date);
            return RequireDate((interval as string)?.ToLowerInvariant() switch {
                "yyyy" => date.AddYears(n),
                "q" => date.AddMonths(checked(3 * n)),
                "m" => date.AddMonths(n),
                "d" or "y" or "w" => date.AddDays(n),
                "ww" => date.AddDays(7L * n),
                "h" => date.AddHours(n),
                "n" => date.AddMinutes(n),
                "s" => date.AddSeconds(n),
                _ => throw new NotSupportedException("Unsupported DateAdd interval.")
            });
        }

        private static int FirstDay(object? value) => value is int day && day is >= 1 and <= 7
            ? day - 1
            : throw new NotSupportedException("Choose a first day from 1 (Sunday) to 7 (Saturday).");

        private static int FirstWeek(object? value) => value is int rule && rule is >= 1 and <= 3 ? rule :
            throw new NotSupportedException("Choose the week containing January 1, the first four-day week or the first full week.");

        private static int WeekOffset(DateTime date, int firstDay) => ((int)date.DayOfWeek + 7 - firstDay) % 7;

        private static int? Weekday(object? value, object? firstDay) {
            if (value == null) return null;
            if (value is not DateTime date) throw new NotSupportedException("Weekday requires a date.");
            return WeekOffset(RequireDate(date), FirstDay(firstDay)) + 1;
        }

        private static int? DatePart(object? interval, object? value, object? firstDay, object? firstWeek) {
            if (value == null) return null;
            if (value is not DateTime date) throw new NotSupportedException("DatePart requires a date.");
            RequireDate(date);
            int day = FirstDay(firstDay);
            int rule = FirstWeek(firstWeek);
            return (interval as string)?.ToLowerInvariant() switch {
                "yyyy" => date.Year,
                "q" => (date.Month - 1) / 3 + 1,
                "m" => date.Month,
                "y" => date.DayOfYear,
                "d" => date.Day,
                "w" => WeekOffset(date, day) + 1,
                "ww" => WeekNumber(date, day, rule),
                "h" => date.Hour,
                "n" => date.Minute,
                "s" => date.Second,
                _ => throw new NotSupportedException("Unsupported DatePart interval.")
            };
        }

        private static int WeekNumber(DateTime date, int day, int rule) {
            // January 1 always starts week one under rule 1, even in a partial week.
            if (rule == 1) return 1 + (date.DayOfYear - 1 + WeekOffset(new DateTime(date.Year, 1, 1), day)) / 7;

            // A week belongs to the year of its fourth day (rule 2) or first
            // day (rule 3). Use ordinals to avoid stepping beyond December 9999.
            int ordinal = date.DayOfYear - WeekOffset(date, day) + (rule == 2 ? 3 : 0);
            if (ordinal <= 0) ordinal += DateTime.IsLeapYear(date.Year - 1) ? 366 : 365;
            else if (ordinal > (DateTime.IsLeapYear(date.Year) ? 366 : 365)) return 1;
            return 1 + (ordinal - 1) / 7;
        }

        private static int? DateDiff(object? interval, object? start, object? end, object? firstDay, object? firstWeek) {
            if (start == null || end == null) return null;
            if (start is not DateTime first || end is not DateTime last)
                throw new NotSupportedException("DateDiff requires two dates.");
            RequireDate(first);
            RequireDate(last);
            int day = FirstDay(firstDay);
            // The first-week rule affects week numbers, never the number of boundaries.
            FirstWeek(firstWeek);
            // "w" counts whole seven-day spans between dates. "ww" counts
            // boundaries at the chosen weekday, even across a change of year.
            if (string.Equals(interval as string, "w", StringComparison.OrdinalIgnoreCase))
                return (last.Date - first.Date).Days / 7;
            // Count crossed calendar boundaries, including for negative differences.
            long Index(DateTime value) => (interval as string)?.ToLowerInvariant() switch {
                "yyyy" => value.Year,
                "q" => value.Year * 4 + (value.Month - 1) / 3,
                "m" => value.Year * 12 + value.Month - 1,
                "d" or "y" => value.Ticks / TimeSpan.TicksPerDay,
                "ww" => (value.Ticks / TimeSpan.TicksPerDay - WeekOffset(value, day)) / 7,
                "h" => value.Ticks / TimeSpan.TicksPerHour,
                "n" => value.Ticks / TimeSpan.TicksPerMinute,
                "s" => value.Ticks / TimeSpan.TicksPerSecond,
                _ => throw new NotSupportedException("Unsupported DateDiff interval.")
            };
            return checked((int)(Index(last) - Index(first)));
        }
    }
}
