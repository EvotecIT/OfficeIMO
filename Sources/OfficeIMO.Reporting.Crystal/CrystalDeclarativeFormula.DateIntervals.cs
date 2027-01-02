using System.Globalization;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand DateInterval(string function, Operand[] inputs) {
            bool diff = function == "DATEDIFF";
            int firstDay = diff ? 3 : 2;
            Require(inputs.Length >= firstDay && inputs.Length <= 4 && inputs[0].Type == FieldType.String
                && IsDateType(inputs[1].Type) && (!diff || IsDateType(inputs[2].Type)),
                "Expected a calendar interval and compatible date or time values.");
            if (inputs.Length > firstDay) IntegerArgument(inputs[firstDay], 1, 7);
            if (!diff && inputs.Length > 3) IntegerArgument(inputs[3], 1, 3);

            string name = _name;
            bool clock = inputs[1].Type == FieldType.Time || diff && inputs[2].Type == FieldType.Time;
            Require(!diff || !clock || inputs[1].Type == inputs[2].Type, "A Time comparison requires two Time values.");
            return Call(FieldType.Number, inputs, (values, _, _) => {
                string interval = ((string)values[0]).ToUpperInvariant();
                if (clock && interval is not ("H" or "N" or "S")) throw OutOfRange(name);
                var value = (DateTime)values[1];
                var start = values.Length > firstDay ? (DayOfWeek)(Integer(values[firstDay], 1, 7, name) - 1) : DayOfWeek.Sunday;
                if (diff) return (double)Difference(interval, value, (DateTime)values[2], start, name);
                var rule = values.Length <= 3 ? CalendarWeekRule.FirstDay : Integer(values[3], 1, 3, name) switch {
                    1 => CalendarWeekRule.FirstDay, 2 => CalendarWeekRule.FirstFourDayWeek, _ => CalendarWeekRule.FirstFullWeek
                };
                return (double)(interval switch {
                    "YYYY" => value.Year, "Q" => (value.Month - 1) / 3 + 1, "M" => value.Month,
                    "Y" => value.DayOfYear, "D" => value.Day, "W" => DaysFromWeekStart(value, start) + 1,
                    "WW" => new GregorianCalendar().GetWeekOfYear(value, rule, start),
                    "H" => value.Hour, "N" => value.Minute, "S" => value.Second,
                    _ => throw OutOfRange(name)
                });
            }, integer: true);
        }

        private static int DaysFromWeekStart(DateTime value, DayOfWeek first) => (7 + (int)value.DayOfWeek - (int)first) % 7;

        private static long Difference(string unit, DateTime from, DateTime to, DayOfWeek start, string name) {
            int days = (to.Date - from.Date).Days;
            int years = to.Year - from.Year;
            return unit switch {
                "YYYY" => years,
                "Q" => 4 * years + (to.Month - 1) / 3 - (from.Month - 1) / 3,
                "M" => 12 * years + to.Month - from.Month,
                "D" or "Y" => days,
                "W" => days / 7,
                "WW" => (days - DaysFromWeekStart(to, start) + DaysFromWeekStart(from, start)) / 7,
                "H" => to.Ticks / TimeSpan.TicksPerHour - from.Ticks / TimeSpan.TicksPerHour,
                "N" => to.Ticks / TimeSpan.TicksPerMinute - from.Ticks / TimeSpan.TicksPerMinute,
                "S" => to.Ticks / TimeSpan.TicksPerSecond - from.Ticks / TimeSpan.TicksPerSecond,
                _ => throw OutOfRange(name)
            };
        }
    }
}
