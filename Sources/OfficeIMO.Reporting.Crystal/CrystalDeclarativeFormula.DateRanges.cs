namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private static Interval DateRange(string function, DateTime today, string name) {
            var year = new DateTime(today.Year, 1, 1);
            var month = new DateTime(today.Year, today.Month, 1);
            try {
                var sunday = today.AddDays(-(int)today.DayOfWeek);
                // Both endpoints are included. Use the guide's worked boundary tables for
                // the seven-day window and the adjacent ageing and future buckets.
                return function switch {
                    "WEEKTODATEFROMSUN" => Closed(sunday, today),
                    "MONTHTODATE" => Closed(month, today),
                    "YEARTODATE" => Closed(year, today),
                    "LAST7DAYS" => Days(-6, 0),
                    "LAST4WEEKSTOSUN" => Closed(sunday.AddDays(-27), sunday),
                    "LASTFULLWEEK" => Closed(sunday.AddDays(-7), sunday.AddDays(-1)),
                    "LASTFULLMONTH" => Closed(month.AddMonths(-1), month.AddDays(-1)),
                    "ALLDATESTOTODAY" => new Interval(null, false, today, true),
                    "ALLDATESTOYESTERDAY" => new Interval(null, false, today.AddDays(-1), true),
                    "ALLDATESFROMTODAY" => new Interval(today, true, null, false),
                    "ALLDATESFROMTOMORROW" => new Interval(today.AddDays(1), true, null, false),
                    "AGED0TO30DAYS" => Days(-30, 0),
                    "AGED31TO60DAYS" => Days(-60, -31),
                    "AGED61TO90DAYS" => Days(-90, -61),
                    "OVER90DAYS" => new Interval(null, false, today.AddDays(-91), true),
                    "NEXT30DAYS" => Days(0, 30),
                    "NEXT31TO60DAYS" => Days(31, 60),
                    "NEXT61TO90DAYS" => Days(61, 90),
                    "NEXT91TO365DAYS" => Days(91, 365),
                    "CALENDAR1STQTR" => Months(1, 3),
                    "CALENDAR2NDQTR" => Months(4, 6),
                    "CALENDAR3RDQTR" => Months(7, 9),
                    "CALENDAR4THQTR" => Months(10, 12),
                    "CALENDAR1STHALF" => Months(1, 6),
                    "CALENDAR2NDHALF" => Months(7, 12),
                    "LASTYEARMTD" => Closed(month.AddYears(-1), today.AddYears(-1)),
                    "LASTYEARYTD" => Closed(year.AddYears(-1), today.AddYears(-1)),
                    _ => throw OutOfRange(name)
                };
            } catch (ArgumentOutOfRangeException) {
                throw OutOfRange(name);
            }

            Interval Closed(DateTime lower, DateTime upper) => lower.Year >= 100
                ? new Interval(lower, true, upper, true) : throw OutOfRange(name);
            Interval Days(int start, int end) => Closed(today.AddDays(start), today.AddDays(end));
            Interval Months(int start, int end) => Closed(new DateTime(today.Year, start, 1),
                new DateTime(today.Year, end, DateTime.DaysInMonth(today.Year, end)));
        }
    }
}
