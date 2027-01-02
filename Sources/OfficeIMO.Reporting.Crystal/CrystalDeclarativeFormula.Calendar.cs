using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand DateConstructor(FieldType type, Operand[] arguments) {
            bool includeTime = type == FieldType.DateTime;
            string name = _name;
            if (arguments.Length == 1) {
                var source = arguments[0].Type;
                if (source == FieldType.String)
                    return Call(type, arguments, (values, scope, _) =>
                        TryCalendarText((string)values[0], type, scope, out var value) ? value : throw OutOfRange(name));
                if (source == FieldType.Number)
                    return Call(type, arguments, (values, _, _) => FromCalendarNumber((double)values[0], type, name));
                Require(IsDateType(source) && (source == type || source == FieldType.DateTime || includeTime && source == FieldType.Date),
                    "The calendar conversion requires a compatible value.");
                return Call(type, arguments, (values, _, _) => CalendarPart((DateTime)values[0], type));
            }
            if (includeTime && arguments.Length == 2) {
                Signature(arguments, FieldType.Date, FieldType.Time);
                return Call(type, arguments, (values, _, _) => ((DateTime)values[0]).Date + ((DateTime)values[1]).TimeOfDay);
            }
            if (type == FieldType.Time) {
                Signature(arguments, FieldType.Number, FieldType.Number, FieldType.Number);
                IntegerArgument(arguments[0], 0, 23);
                IntegerArgument(arguments[1], 0, 59);
                IntegerArgument(arguments[2], 0, 59);
                return Call(type, arguments, (values, _, _) => CalendarEpoch.Add(new TimeSpan(
                    Integer(values[0], 0, 23, name), Integer(values[1], 0, 59, name), Integer(values[2], 0, 59, name))));
            }

            Require(arguments.Length == 3 || includeTime && arguments.Length == 6,
                "The date requires year, month and day and an optional time.");
            IntegerArgument(arguments[0], 100, 9999);
            IntegerArgument(arguments[1], 1, 12);
            IntegerArgument(arguments[2], 1, 31);
            if (arguments.Length == 6) {
                IntegerArgument(arguments[3], 0, 23);
                IntegerArgument(arguments[4], 0, 59);
                IntegerArgument(arguments[5], 0, 59);
            }
            if (arguments.All(input => input.Definition is ReportExpressionDefinition.IntegerLiteral)) {
                var constants = arguments.Select(input => (object)(double)((ReportExpressionDefinition.IntegerLiteral)input.Definition!).Value).ToArray();
                Require((double)constants[2] <= DateTime.DaysInMonth((int)(double)constants[0], (int)(double)constants[1]),
                    "Date requires a valid calendar date.");
                return Constant(type, BuildDate(constants, name));
            }
            return Call(type, arguments, (values, _, _) => BuildDate(values, name));
        }

        private static DateTime BuildDate(object[] values, string name) {
            int year = Integer(values[0], 100, 9999, name);
            int month = Integer(values[1], 1, 12, name);
            int day = Integer(values[2], 1, DateTime.DaysInMonth(year, month), name);
            return values.Length == 3 ? new DateTime(year, month, day)
                : new DateTime(year, month, day, Integer(values[3], 0, 23, name),
                    Integer(values[4], 0, 59, name), Integer(values[5], 0, 59, name));
        }

        private Operand CalendarFunction(string function, Operand[] inputs) {
            string name = _name;
            if (function == "DATEADD") {
                Require(inputs.Length == 3 && inputs[0].Type == FieldType.String && inputs[1].Type == FieldType.Number
                    && IsDateType(inputs[2].Type), "DateAdd needs an interval, the number of intervals and a date or datetime.");
                return Call(FieldType.DateTime, inputs, (args, _, _) =>
                    AddInterval((string)args[0], Integer(args[1], int.MinValue, int.MaxValue, name), (DateTime)args[2], name));
            }
            if (function is "WEEKDAY" or "DAYOFWEEK") {
                Require(inputs.Length is 1 or 2 && inputs[0].Type is FieldType.Date or FieldType.DateTime,
                    "The weekday requires a date and an optional first day of the week.");
                if (inputs.Length == 2) IntegerArgument(inputs[1], 1, 7);
                return Call(FieldType.Number, inputs, (args, _, _) => {
                    var first = args.Length == 1 ? DayOfWeek.Sunday : (DayOfWeek)(Integer(args[1], 1, 7, name) - 1);
                    return 1d + DaysFromWeekStart((DateTime)args[0], first);
                }, integer: true);
            }
            if (function is "MONTHNAME" or "WEEKDAYNAME") {
                bool month = function == "MONTHNAME";
                Require(inputs.Length >= 1 && inputs.Length <= (month ? 2 : 3) && (inputs.Length == 1 || inputs[1].Type == FieldType.Boolean),
                    "The calendar name requires a number and optional abbreviation flag.");
                IntegerArgument(inputs[0], 1, month ? 12 : 7);
                if (inputs.Length == 3) IntegerArgument(inputs[2], 1, 7);
                return Call(FieldType.String, inputs, (args, scope, _) => {
                    int number = Integer(args[0], 1, month ? 12 : 7, name);
                    bool abbreviated = args.Length >= 2 && (bool)args[1];
                    var format = scope.Culture.DateTimeFormat;
                    if (month) return abbreviated ? format.GetAbbreviatedMonthName(number) : format.GetMonthName(number);
                    int offset = args.Length == 3 ? Integer(args[2], 1, 7, name) - 1 : 0;
                    var day = (DayOfWeek)((number - 1 + offset) % 7);
                    return abbreviated ? format.GetAbbreviatedDayName(day) : format.GetDayName(day);
                });
            }
            Require(inputs.Length == 1 && IsDateType(inputs[0].Type)
                && (inputs[0].Type != FieldType.Time || function is "HOUR" or "MINUTE" or "SECOND"),
                "Expected a compatible date or time value.");
            return Call(FieldType.Number, inputs, (args, _, _) => {
                var date = (DateTime)args[0];
                return (double)(function switch {
                    "DAY" => date.Day, "MONTH" => date.Month, "YEAR" => date.Year,
                    "HOUR" => date.Hour, "MINUTE" => date.Minute, "SECOND" => date.Second,
                    _ => throw OutOfRange(name)
                });
            }, integer: true);
        }

        private static DateTime AddInterval(string interval, int count, DateTime date, string name) {
            try {
                var result = interval.ToUpperInvariant() switch {
                    "YYYY" => date.AddYears(count),
                    "Q" => date.AddMonths(checked(3 * count)),
                    "M" => date.AddMonths(count),
                    "Y" or "D" or "W" => date.AddDays(count),
                    "WW" => date.AddDays(7d * count),
                    "H" => date.AddHours(count),
                    "N" => date.AddMinutes(count),
                    "S" => date.AddSeconds(count),
                    _ => throw OutOfRange(name)
                };
                return result.Year >= 100 ? result : throw OutOfRange(name);
            } catch (Exception error) when (error is ArgumentOutOfRangeException or OverflowException) {
                throw OutOfRange(name);
            }
        }
    }
}
