using System.Globalization;
using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private static readonly DateTime CalendarEpoch = new(1899, 12, 30);
    internal static DateTime TimeValue(DateTimeOffset value) => CalendarEpoch.Add(value.TimeOfDay);

    private sealed partial class Parser {

        private static DateTime CalendarPart(DateTime value, FieldType type) => type switch {
            FieldType.Time => CalendarEpoch.Add(value.TimeOfDay),
            FieldType.Date => value.Date,
            _ => value
        };

        private static DateTime FromCalendarNumber(double days, FieldType type, string name) {
            // Truncation for a Date differs from the time of day of a negative fractional serial.
            if (type == FieldType.Time) days -= Math.Floor(days);
            if (type == FieldType.Date) days = Math.Truncate(days);
            try {
                var value = CalendarEpoch.AddSeconds(Math.Round(days * 86400, MidpointRounding.AwayFromZero));
                if (value.Year < 100) throw OutOfRange(name);
                return CalendarPart(value, type);
            } catch (ArgumentOutOfRangeException) {
                throw OutOfRange(name);
            }
        }

        private Operand RelativeDate(bool clock, Operand[] inputs) {
            Signature(inputs, FieldType.Number, FieldType.Number, FieldType.Number);
            string name = _name;
            return Call(clock ? FieldType.Time : FieldType.Date, inputs, (args, _, _) => {
                int a = Integer(args[0], clock ? int.MinValue : 100, clock ? int.MaxValue : 9999, name);
                int b = Integer(args[1], int.MinValue, int.MaxValue, name);
                int c = Integer(args[2], int.MinValue, int.MaxValue, name);
                if (clock) {
                    long seconds = (a * 3600L + b * 60L + c) % 86400;
                    return CalendarEpoch.AddSeconds(seconds < 0 ? seconds + 86400 : seconds);
                }
                try {
                    var date = new DateTime(a, 1, 1).AddMonths(checked(b - 1)).AddDays(c - 1d);
                    return date.Year >= 100 ? date : throw OutOfRange(name);
                } catch (Exception error) when (error is ArgumentOutOfRangeException or OverflowException) {
                    throw OutOfRange(name);
                }
            });
        }

        private Operand IsCalendarText(string function, Operand[] inputs) {
            Signature(inputs, FieldType.String);
            FieldType type = function switch {
                "ISDATE" => FieldType.Date, "ISTIME" => FieldType.Time, _ => FieldType.DateTime
            };
            return Call(FieldType.Boolean, inputs, (values, scope, token) => TryCalendarText((string)values[0], type, scope, out _));
        }

        private Operand LegacyCalendar(string function, Operand[] inputs) {
            bool text = function.StartsWith("DTS", StringComparison.Ordinal);
            bool window = function.EndsWith("2000", StringComparison.Ordinal);
            var expected = text ? FieldType.String : function == "DATETO2000" ? FieldType.Date : FieldType.DateTime;
            if (window) {
                Signature(inputs, expected, FieldType.Number);
                IntegerArgument(inputs[1], 0, 99);
            } else Signature(inputs, expected);
            var type = function switch {
                "DATETO2000" or "DTSTODATE" or "DATETIMETODATE" => FieldType.Date,
                "DTSTOTIMEFIELD" or "DATETIMETOTIME" => FieldType.Time,
                "DTSTOSECONDS" or "DATETIMETOSECONDS" => FieldType.Number,
                "DTSTO2000" or "DTSTOTIMESTRING" => FieldType.String,
                _ => FieldType.DateTime
            };
            string name = _name;
            return Call(type, inputs, (args, scope, _) => {
                int pivot = window ? Integer(args[1], 0, 99, name) : -1;
                DateTime date;
                if (text) {
                    var stamp = (string)args[0];
                    scope.SpendWork(1L + stamp.Length);
                    if (stamp.Length > 22 || stamp.IndexOf('\0') >= 0) throw OutOfRange(name);
                    if (window && stamp.Length >= 3 && stamp[2] == '/' && stamp[0] is >= '0' and <= '9' && stamp[1] is >= '0' and <= '9') {
                        int number = 10 * (stamp[0] - '0') + stamp[1] - '0';
                        stamp = (number > pivot ? "19" : "20") + stamp;
                    }
                    if (stamp.EndsWith(".00", StringComparison.Ordinal) || stamp.EndsWith(":00", StringComparison.Ordinal) && stamp.Length == 22)
                        stamp = stamp.Substring(0, stamp.Length - 3);
                    if (!DateTime.TryParseExact(stamp, LegacyStamps, CultureInfo.InvariantCulture, DateTimeStyles.None, out date))
                        throw OutOfRange(name);
                } else date = (DateTime)args[0];
                if (window && date.Year is >= 1900 and <= 1999 && date.Year % 100 <= pivot)
                    date = date.AddYears(100);
                if (type == FieldType.Number) return date.Hour * 3600d + date.Minute * 60d + date.Second;
                if (type == FieldType.String) return date.ToString(window ? "yyyy/MM/dd h:mm:sstt" : "HH:mm:ss", CultureInfo.InvariantCulture);
                return CalendarPart(date, type);
            }, integer: type == FieldType.Number);
        }

        // The second form is what DTSTo2000 returns.
        private static readonly string[] LegacyStamps = ["yyyy/MM/dd HH:mm:ss", "yyyy/MM/dd h:mm:sstt"];
        private static readonly string[] TimeFormats = ["H:mm", "H:mm:ss", "h:mmtt", "h:mm:ss tt", "h:mm tt"];
        private static readonly string[] DateFormats = ["yyyy-MM-dd", "yyyy/MM/dd", "d MMM yyyy", "d MMMM yyyy", "MMMM d, yyyy", "MMM d, yyyy"];
        private static readonly string[] DateTimeFormats = [
            "yyyy-MM-dd'T'HH:mm:ss", "yyyy-MM-dd HH:mm:ss", "yyyy-MM-dd HH:mm",
            "MMMM d, yyyy H:mm:ss", "MMMM d, yyyy h:mmtt", "MMMM d, yyyy h:mm tt"
        ];

        // Do not infer the year from the machine clock, or interpret time zone suffixes in the host's zone.
        private static bool TryCalendarText(string text, FieldType type, ReportScope scope, out DateTime result) {
            result = default;
            scope.SpendWork(1L + text.Length);
            if (text.Length > 256 || text.IndexOf('\0') >= 0) return false;
            var culture = scope.GregorianCulture;
            const DateTimeStyles styles = DateTimeStyles.NoCurrentDateDefault | DateTimeStyles.AllowWhiteSpaces;
            if (type == FieldType.Time) {
                if (!DateTime.TryParseExact(text, TimeFormats, culture, styles, out var time)) return false;
                result = CalendarPart(time, type);
                return true;
            }
            bool parsed = DateTime.TryParseExact(text, DateFormats, culture, styles, out result)
                || DateTime.TryParseExact(text, DateTimeFormats, culture, styles, out result);
            if (!parsed) {
                var format = culture.DateTimeFormat;
                string day = format.ShortDatePattern;
                if (day.IndexOf("yyyy", StringComparison.Ordinal) < 0) return false;
                string[] local = [day, day + " " + format.ShortTimePattern, day + " " + format.LongTimePattern];
                if (!DateTime.TryParseExact(text, local, culture, styles, out result)) return false;
            }
            if (result.Year < 100) return false;
            result = CalendarPart(result, type);
            return true;
        }
    }
}
