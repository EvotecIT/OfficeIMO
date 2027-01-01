using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand ReadDate(int depth, bool includeTime) {
            Expect(TokenKind.Symbol, "(");
            var arguments = ReadArguments(depth);
            Expect(TokenKind.Symbol, ")");
            var type = includeTime ? FieldType.DateTime : FieldType.Date;
            if (arguments.Length == 1 && IsDateType(arguments[0].Type))
                return Call(type, arguments, (values, _, _) => includeTime ? values[0] : ((DateTime)values[0]).Date);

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
            string name = _name;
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
            if (function is "MONTHNAME" or "WEEKDAYNAME") {
                bool month = function == "MONTHNAME";
                Require(inputs.Length is 1 or 2 && (inputs.Length == 1 || inputs[1].Type == FieldType.Boolean),
                    "The calendar name requires a number and optional abbreviation flag.");
                IntegerArgument(inputs[0], 1, month ? 12 : 7);
                return Call(FieldType.String, inputs, (args, scope, _) => {
                    int number = Integer(args[0], 1, month ? 12 : 7, name);
                    bool abbreviated = args.Length == 2 && (bool)args[1];
                    var format = scope.Culture.DateTimeFormat;
                    if (month) return abbreviated ? format.GetAbbreviatedMonthName(number) : format.GetMonthName(number);
                    var day = (DayOfWeek)(number - 1);
                    return abbreviated ? format.GetAbbreviatedDayName(day) : format.GetDayName(day);
                });
            }
            Require(inputs.Length == 1 && IsDateType(inputs[0].Type), "Expected one date or datetime operand.");
            return Call(FieldType.Number, inputs, (args, _, _) => {
                var date = (DateTime)args[0];
                return (double)(function switch {
                    "DAY" => date.Day, "MONTH" => date.Month, "YEAR" => date.Year,
                    "HOUR" => date.Hour, "MINUTE" => date.Minute, "SECOND" => date.Second,
                    "WEEKDAY" or "DAYOFWEEK" => (int)date.DayOfWeek + 1,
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
